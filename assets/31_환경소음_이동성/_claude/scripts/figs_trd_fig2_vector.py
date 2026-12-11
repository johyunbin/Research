# -*- coding: utf-8 -*-
# Fig. 2 (TR-D) 벡터 재작도 — 사용자가 수정한 세로 배치(2026-09-22)를 그대로 따름.
# (a) 개념도: 거리두기 → 동 이동량 → 도시소음(β), 기상·달력 / 센서 오프셋·드리프트(점선 교란)
# (b) 고정효과 단계: 원시 S-DoT → +센서 FE → +날짜 FE → 식별 변동
# 출력: PDF(벡터, 글꼴 내장) + PNG 800 dpi(단일 단 폭 기준 선그림 1000 dpi 요건 충족 폭)
import os, sys
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
import figstyle_v2 as FS
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch

FS.apply_style()
plt.rcParams.update({"pdf.fonttype": 42, "ps.fonttype": 42})
OUT = os.path.join(FS.ROOT, "_claude", "figures_trd")

BLUE_F, BLUE_E = "#EAF1F8", "#4F6D8F"
ORNG_F, ORNG_E, ORNG_T = "#FCEFE4", "#C8651B", "#C8651B"
GRN_F, GRN_E = "#E7F2EA", "#5B9A6B"
GREY_E, TXT, NOTE = "#8A8A8A", "#1A1A1A", "#555555"

fig = plt.figure(figsize=(5.6, 7.0))
ax = fig.add_axes([0, 0, 1, 1]); ax.set_xlim(0, 10); ax.set_ylim(0, 12.5); ax.axis("off")


def box(x0, y0, w, h, text, fc, ec, bold=False, fs=10.0):
    ax.add_patch(FancyBboxPatch((x0, y0), w, h, boxstyle="square,pad=0", fc=fc, ec=ec, lw=1.3))
    ax.text(x0 + w / 2, y0 + h / 2, text, ha="center", va="center", fontsize=fs, color=TXT,
            fontweight="bold" if bold else "normal", linespacing=1.35)


def arrow(p0, p1, color="#333333", ls="-", rad=0.0, lw=1.3):
    ax.add_patch(FancyArrowPatch(p0, p1, arrowstyle="-|>", mutation_scale=12, color=color, lw=lw, ls=ls,
                                 connectionstyle=f"arc3,rad={rad}", shrinkA=0, shrinkB=0))


# ---------------- (a) ----------------
ax.text(0.15, 11.55, "(a)", fontsize=12, fontweight="bold", va="center")
box(0.25, 9.75, 3.05, 1.25, "Graded social distancing\n(2020-2022)", BLUE_F, BLUE_E)
box(3.85, 9.75, 3.05, 1.25, "Neighbourhood mobility\n(de-facto population)", BLUE_F, BLUE_E, bold=True)
box(7.35, 8.35, 2.45, 1.25, "Urban noise\n(S-DoT sensor)", ORNG_F, ORNG_E, bold=True)
box(0.25, 6.95, 3.05, 1.25, "Weather · day of week\nholidays · season", "white", GREY_E)
box(3.85, 6.95, 3.05, 1.25, "Sensor calibration offset\n+ multi-year drift", "white", GREY_E)
arrow((3.30, 10.375), (3.85, 10.375))
arrow((6.90, 10.05), (7.85, 9.60), color=ORNG_E)
ax.text(8.15, 10.35, "dose-response β", fontsize=10, color=ORNG_T, style="italic", ha="left", va="center")
arrow((1.75, 8.20), (7.35, 9.00), color=GREY_E, ls=(0, (4, 3)), rad=-0.22, lw=1.1)
arrow((6.90, 7.90), (7.60, 8.35), color=GREY_E, ls=(0, (4, 3)), lw=1.1)

# ---------------- (b) ----------------
ax.text(0.15, 6.20, "(b)", fontsize=12, fontweight="bold", va="center")
X0, W = 0.25, 4.85
steps = [(5.00, 0.85, "Raw S-DoT level", "white", GREY_E, "offset, drift, weather, trends"),
         (3.75, 0.85, "+ Sensor fixed effects", BLUE_F, BLUE_E, "removes sensor offset"),
         (2.50, 0.85, "+ Date fixed effects", BLUE_F, BLUE_E, "removes date-common shocks"),
         (0.30, 1.55, "Identifying variation:\nsame-day differences in mobility\nacross neighbourhoods", GRN_F, GRN_E, None)]
for i, (y0, h, t, fc, ec, note) in enumerate(steps):
    box(X0, y0, W, h, t, fc, ec, bold=True)
    if note:
        ax.text(X0 + W + 0.35, y0 + h / 2, note, fontsize=9.6, color=NOTE, ha="left", va="center")
    if i < len(steps) - 1:
        ny0, nh = steps[i + 1][0], steps[i + 1][1]
        arrow((X0 + W / 2, y0), (X0 + W / 2, ny0 + nh))

pdf = os.path.join(OUT, "fig2_identification_vector.pdf")
fig.savefig(pdf, bbox_inches="tight", pad_inches=0.05)
fig.savefig(pdf.replace(".pdf", ".png"), dpi=800, bbox_inches="tight", pad_inches=0.05)
print("→", pdf)
