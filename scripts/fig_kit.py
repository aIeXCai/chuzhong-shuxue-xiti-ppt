# -*- coding: utf-8 -*-
"""分层几何辅助图工具（matplotlib）。

约定：每张图输出到 `OUT/{stem}_{k}.png`：k=0 为不透明底图，k>=1 为透明叠加层，
所有层必须使用同一 `canvas()`（同 xlim/ylim/宽度/DPI），才能按同一位置叠进 PPTX。

常见用法::

    from fig_kit import *
    set_outdir("assets/figs")
    XL, YL, W = (-0.42, 2.86), (-0.46, 3.10), 4.05

    fig, ax = canvas(XL, YL, W)          # 底图
    poly(ax, [A, B, C, A]); dot(ax, A); lab(ax, (0.1, 0.1), "$A$")
    save(fig, "p9_0.png")

    fig, ax = canvas(XL, YL, W, bg=False)  # 第 1 层（透明）
    line(ax, B, O, RED, 2.5)
    save(fig, "p9_1.png", transparent=True)

需要 numpy 的地方自行 `import numpy as np`。
"""
import math
import os
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Arc, Circle, Wedge

INK = "#181818"
GREY = "#6E6E6E"
LGREY = "#9A9A9A"
RED = "#B3261E"
BLUE = "#1F4E79"
GREEN = "#2E6B4F"
RULE = "#DDDBD6"
GRID = "#ECE9E3"

DPI = 220
OUT = Path(os.environ.get("XITI_FIGS_DIR", "assets/figs"))


def set_font(family=None):
    """中文字体：Mac 默认 Hiragino Sans GB，Win 可传 Microsoft YaHei。"""
    fam = family or os.environ.get("XITI_CJK_FONT", "Hiragino Sans GB")
    plt.rcParams.update({
        "font.family": fam,
        "mathtext.fontset": "stix",
        "axes.unicode_minus": False,
    })


def set_outdir(path):
    global OUT
    OUT = Path(path)
    OUT.mkdir(parents=True, exist_ok=True)
    return OUT


def U(v):
    n = math.hypot(v[0], v[1])
    return (v[0] / n, v[1] / n)


def sub(p, q):
    return (p[0] - q[0], p[1] - q[1])


def add(p, q, k=1.0):
    return (p[0] + q[0] * k, p[1] + q[1] * k)


def mid(p, q):
    return ((p[0] + q[0]) / 2, (p[1] + q[1]) / 2)


def canvas(xlim, ylim, w_in, bg=True, equal=True, dpi=DPI):
    """固定坐标范围的画布；同一张图的各层必须用相同参数。"""
    dx = xlim[1] - xlim[0]
    dy = ylim[1] - ylim[0]
    h_in = w_in * dy / dx
    fig = plt.figure(figsize=(w_in, h_in), dpi=dpi)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(*xlim)
    ax.set_ylim(*ylim)
    ax.set_aspect("equal" if equal else "auto", adjustable="box")
    ax.axis("off")
    fig.patch.set_facecolor("white")
    if not bg:
        fig.patch.set_alpha(0)
        ax.set_facecolor("none")
    return fig, ax


def save(fig, name, transparent=False):
    """保存到 OUT/name；不要用 bbox_inches='tight'，否则各层尺寸会变。"""
    fig.savefig(OUT / name, dpi=DPI, transparent=transparent,
                facecolor="none" if transparent else "white")
    plt.close(fig)


def line(ax, p, q, color=INK, lw=2.0, ls="-", z=3, alpha=1.0):
    ax.plot([p[0], q[0]], [p[1], q[1]], color=color, lw=lw, ls=ls, zorder=z,
            solid_capstyle="round", alpha=alpha)


def poly(ax, pts, color=INK, lw=1.3, z=5, ls="-"):
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    ax.plot(xs, ys, color=color, lw=lw, ls=ls, zorder=z,
            solid_capstyle="round", solid_joinstyle="round")


def dot(ax, p, color=INK, ms=4.6, z=7, mfc=None):
    ax.plot([p[0]], [p[1]], marker="o", ms=ms, color=color, mfc=mfc or color,
            mec=color, mew=0.0, zorder=z)


def ring(ax, p, color=BLUE, ms=9, z=7, mew=1.6):
    ax.plot([p[0]], [p[1]], marker="o", ms=ms, color="none", mfc="none",
            mec=color, mew=mew, zorder=z)


_BAD_GLYPH = {
    "\u2212": "-",   # −  Hiragino Sans GB 缺字形
    "\u00bd": "1/2",  # ½
    "\u00bc": "1/4",
    "\u00be": "3/4",
    "\u2460": "(1)", "\u2461": "(2)", "\u2462": "(3)", "\u2463": "(4)",
    "\u2464": "(5)", "\u2465": "(6)", "\u2466": "(7)", "\u2467": "(8)",
    "\u2713": "对", "\u2717": "错",
}


def _safe_glyphs(s):
    """把 CJK 字体缺字形的符号换成 ASCII/中文，避免图里出现方框。"""
    if not isinstance(s, str):
        return s
    for a, b in _BAD_GLYPH.items():
        s = s.replace(a, b)
    return s


def lab(ax, p, s, color=INK, size=11, ha="center", va="center", z=9,
        bold=False, bbox=False, alpha=1.0):
    """文字标注。注意：曲线/几何图上的点标签不要用 bbox=True 白底（会盖住线条），
    坐标点标签请放到空白区域或图外。"""
    s = _safe_glyphs(s)
    kw = dict(color=color, fontsize=size, ha=ha, va=va, zorder=z, alpha=alpha)
    if bold:
        kw["fontweight"] = "bold"
    if bbox:
        kw["bbox"] = dict(boxstyle="round,pad=0.16", fc="white", ec="none", alpha=0.92)
    ax.text(p[0], p[1], s, **kw)


def arc_angles(V, P1, P2):
    a1 = math.degrees(math.atan2(P1[1] - V[1], P1[0] - V[0]))
    a2 = math.degrees(math.atan2(P2[1] - V[1], P2[0] - V[0]))
    d = (a2 - a1) % 360
    if d <= 180:
        return a1, a1 + d
    return a2, a2 + (360 - d)


def angle_arc(ax, V, P1, P2, r, color=BLUE, lw=1.5, z=6, ls="-"):
    t1, t2 = arc_angles(V, P1, P2)
    ax.add_patch(Arc(V, 2 * r, 2 * r, theta1=t1, theta2=t2, color=color,
                     lw=lw, ls=ls, zorder=z))


def angle_pos(V, P1, P2, r):
    t1, t2 = arc_angles(V, P1, P2)
    a = math.radians((t1 + t2) / 2)
    return (V[0] + r * math.cos(a), V[1] + r * math.sin(a))


def right_angle(ax, V, P1, P2, s=0.10, color=BLUE, lw=1.4, z=6):
    u1 = U(sub(P1, V))
    u2 = U(sub(P2, V))
    p1 = add(V, u1, s)
    p2 = add(add(V, u1, s), u2, s)
    p3 = add(V, u2, s)
    poly(ax, [p1, p2, p3], color=color, lw=lw, z=z)


def sector(ax, V, r, start_deg, end_deg, color=BLUE, alpha=0.15, z=1):
    ax.add_patch(Wedge(V, r, start_deg, end_deg, fc=color, alpha=alpha,
                       ec="none", zorder=z))


def ticks(ax, A, B, n=1, size=0.075, color=INK, lw=1.3, z=6, frac=0.5, gap=0.055):
    d = U(sub(B, A))
    nv = (-d[1], d[0])
    c0 = add(A, sub(B, A), frac)
    for i in range(n):
        c = add(c0, d, (i - (n - 1) / 2) * gap)
        line(ax, add(c, nv, size), add(c, nv, -size), color, lw, z=z)


def par_marks(ax, A, B, frac=0.5, color=INK, lw=1.3, size=0.095, z=6, gap=0.11):
    d = U(sub(B, A))
    n = (-d[1], d[0])
    c0 = add(A, sub(B, A), frac)
    for k in (-gap, gap):
        tip = add(c0, d, k)
        p1 = (tip[0] - d[0] * size + n[0] * size * 0.62,
              tip[1] - d[1] * size + n[1] * size * 0.62)
        p2 = (tip[0] - d[0] * size - n[0] * size * 0.62,
              tip[1] - d[1] * size - n[1] * size * 0.62)
        poly(ax, [p1, tip, p2], color=color, lw=lw, z=z)


def axis_arrow(ax, p1, p2, color=INK, lw=1.2):
    ax.annotate("", xy=p2, xytext=p1,
                arrowprops=dict(arrowstyle="-|>", color=color, lw=lw,
                                mutation_scale=10, shrinkA=0, shrinkB=0), zorder=2)


def circle(ax, O, r, color=INK, lw=2.0, z=2, fill=False):
    ax.add_patch(Circle(O, r, fill=fill, ec=color, lw=lw, zorder=z))


def compose(stem, ks, out=None, ext=".png"):
    """把若干层按顺序叠成一张 PNG 供目检（需要 Pillow）。

    没有 `{stem}_0.png` 底图时不报错：用第一层尺寸建白底（也能看纯叠加层）。
    """
    from PIL import Image
    ks = list(ks)
    p0 = OUT / f"{stem}_0{ext}"
    if p0.exists() and 0 not in ks:
        ks = [0] + ks
    paths = []
    for k in ks:
        f = OUT / f"{stem}_{k}{ext}"
        if not f.exists():
            if k == 0:
                continue
            raise FileNotFoundError(f"缺少图层：{f}")
        paths.append(f)
    if not paths:
        raise FileNotFoundError(f"没有可合成的图层：{stem}")
    layers = [Image.open(f).convert("RGBA") for f in paths]
    base = Image.new("RGBA", layers[0].size, (255, 255, 255, 255))
    for im in layers:
        base = Image.alpha_composite(base, im)
    if out:
        base.convert("RGB").save(out)
    return base.convert("RGB")
