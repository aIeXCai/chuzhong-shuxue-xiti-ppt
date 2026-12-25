# -*- coding: utf-8 -*-
"""重新生成模板配图（p4：第 (1) 问证 SSS；p5：第 (2) 问勾股求 AD）。

运行：/opt/miniconda3/bin/python3 figs_gen.py
输出到 ../assets/templates/figs/p4_*.png、p5_*.png。
"""
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent.parent / "scripts"))
from fig_kit import *  # noqa: F401,F403

set_outdir(str(HERE / "figs"))
set_font()

A = (0.0, 2.5)
B = (-1.5, 0.0)
C = (1.5, 0.0)
D = (0.0, 0.0)
XL, YL, W = (-2.0, 2.0), (-0.55, 2.95), 3.0


def tri(ax, with_ad=False):
    line(ax, B, A, INK, 2.0)
    line(ax, A, C, INK, 2.0)
    line(ax, B, C, INK, 2.0)
    if with_ad:
        line(ax, A, D, INK, 1.8)
    for p in (A, B, C, D):
        dot(ax, p, INK, 4.2)
    lab(ax, (0.0, 2.72), "A", size=11)
    lab(ax, (-1.66, -0.03), "B", size=11)
    lab(ax, (1.66, -0.03), "C", size=11)
    lab(ax, (0.0, -0.28), "D", size=11)


def tick_marks(ax, m, half=0.085, gap=0.055, color=BLUE, lw=1.5):
    """在点 m 处画垂直于所在线段的短记号（默认单条）。"""
    return half, gap, color, lw


# ---------------- p4_0 底图：原图（无 AD）
fig, ax = canvas(XL, YL, W)
tri(ax)
save(fig, "p4_0.png")

# ---------------- p4_1：连接 AD
fig, ax = canvas(XL, YL, W, bg=False)
line(ax, A, D, RED, 2.2, z=5)
lab(ax, (0.16, 1.30), "AD", color=RED, size=10.5, ha="left")
save(fig, "p4_1.png", transparent=True)

# ---------------- p4_2：AB=AC 双记号、BD=DC 单记号
fig, ax = canvas(XL, YL, W, bg=False)
for P, Q in ((A, B), (A, C)):
    mx, my = (P[0] + Q[0]) / 2, (P[1] + Q[1]) / 2
    dx, dy = Q[0] - P[0], Q[1] - P[1]
    L = (dx * dx + dy * dy) ** 0.5
    ux, uy = -dy / L, dx / L          # 垂直于边的单位向量
    tx, ty = dx / L, dy / L           # 沿边方向的单位向量
    for off in (-0.045, 0.045):
        px, py = mx + tx * off, my + ty * off
        line(ax, (px - ux * 0.075, py - uy * 0.075), (px + ux * 0.075, py + uy * 0.075),
             GREEN, 1.5, z=6)
for xv in (-0.75, 0.75):
    line(ax, (xv, -0.07), (xv, 0.07), BLUE, 1.6, z=6)
save(fig, "p4_2.png", transparent=True)

# ---------------- p4_3：∠ADB = 90°
fig, ax = canvas(XL, YL, W, bg=False)
right_angle(ax, D, A, B, s=0.20, color=RED, lw=1.4)
lab(ax, (-0.42, 0.34), r"$90^\circ$", color=RED, size=10)
save(fig, "p4_3.png", transparent=True)

# ---------------- p5_0 底图：AD 已连好
fig, ax = canvas(XL, YL, W)
tri(ax, with_ad=True)
save(fig, "p5_0.png")

# ---------------- p5_1：BD = DC = 3
fig, ax = canvas(XL, YL, W, bg=False)
lab(ax, (-0.75, -0.30), "3", color=BLUE, size=10.5)
lab(ax, (0.75, -0.30), "3", color=BLUE, size=10.5)
lab(ax, (0.02, -0.56), "", size=6)
save(fig, "p5_1.png", transparent=True)

# ---------------- p5_2：AD⊥BC
fig, ax = canvas(XL, YL, W, bg=False)
right_angle(ax, D, A, C, s=0.20, color=RED, lw=1.4)
lab(ax, (0.44, 0.34), r"$90^\circ$", color=RED, size=10)
save(fig, "p5_2.png", transparent=True)

# ---------------- p5_3：AD = 4（斜边 AB=AC=5）
fig, ax = canvas(XL, YL, W, bg=False)
lab(ax, (-0.24, 1.28), "4", color=RED, size=12.5, bold=True)
lab(ax, (-0.83, 1.44), "5", color=GREY, size=10.5)
lab(ax, (0.83, 1.44), "5", color=GREY, size=10.5)
save(fig, "p5_3.png", transparent=True)

print("template figs done")
