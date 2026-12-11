# -*- coding: utf-8 -*-
# Fig. 10 (TR-D): 실측 도로 교통량과의 연계. 그래프 위 수치·설명문 없음(수치는 본문·캡션).
# (a) 도시 전체 주간 교통량·체류 인구 지수(같은 달 이후 기준기간 = 1), 주 평균, 강한 제한기 음영
# (b) 체류 dose → ln 주간 교통량 (이원 demean, 십분위 평균 ± 95% CI, 추정 기울기 직선)
# (c) ln 주간 교통량 → Lday (조사지점 200 m 이내 센서, 이원 demean, 십분위 평균 ± 95% CI, 추정 기울기 직선)
import os, sys, json
import numpy as np
import pandas as pd
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
import figstyle_v2 as FS
import matplotlib.pyplot as plt
import matplotlib.dates as mdates

FS.apply_style()
OUT = os.path.join(FS.ROOT, "_claude", "figures_trd")
C = os.path.join(OUT, "cache")
R = json.load(open(os.path.join(FS.P, "topis_results.json"), encoding="utf-8"))

ix = pd.read_csv(os.path.join(C, "topis_T3_index.csv"), index_col=0, parse_dates=True)
wk = ix.resample("W").mean()
b1 = pd.read_csv(os.path.join(C, "topis_T1_binned.csv"))
b2 = pd.read_csv(os.path.join(C, "topis_T2_binned_200m.csv"))
th = R["T1"]["lp_day_logrel"]["b"]; ph = R["T2"]["200"]["lnV"]["b"]

fig = plt.figure(figsize=(7.0, 6.4))
gs = fig.add_gridspec(2, 2, height_ratios=[1.0, 1.05], hspace=0.42, wspace=0.34)
axA = fig.add_subplot(gs[0, :]); axB = fig.add_subplot(gs[1, 0]); axC = fig.add_subplot(gs[1, 1])

FS.shade_restrictions(axA)
axA.axhline(1.0, color=FS.NEUTRAL, lw=0.7, ls="--", zorder=1)
axA.plot(wk.index, wk["traffic_index"], color=FS.NOISE, lw=1.4, label="Road traffic (count points)")
axA.plot(wk.index, wk["presence_index"], color=FS.MOB, lw=1.4, label="Daytime de-facto population (city total)")
axA.set_ylabel("Index (same month,\npost-lifting = 1)")
axA.set_ylim(0.80, 1.20)
axA.xaxis.set_major_locator(mdates.MonthLocator(bymonth=(1, 7)))
axA.xaxis.set_major_formatter(mdates.DateFormatter("%Y-%m"))
axA.legend(loc="upper center", fontsize=8.2, frameon=False, ncol=2, borderaxespad=0.2)
FS.panel_label(axA, "a", dy=0.02)

for ax, b, slope, col, xl, yl, lab in (
        (axB, b1, th, FS.MOB, "Presence dose (two-way demeaned)", "ln daytime traffic (two-way demeaned)", "b"),
        (axC, b2, ph, FS.NOISE, "ln daytime traffic (two-way demeaned)", "Lday (two-way demeaned, dB)", "c")):
    ax.axhline(0, color="#BBBBBB", lw=0.6, zorder=0); ax.axvline(0, color="#BBBBBB", lw=0.6, zorder=0)
    ax.errorbar(b["x"], b["y"], yerr=1.96 * b["se"], fmt="o", ms=4.2, color=col, ecolor=col, elinewidth=0.9,
                capsize=2, label="Decile mean ± 95% CI")
    xx = np.linspace(b["x"].min() * 1.08, b["x"].max() * 1.08, 50)
    ax.plot(xx, slope * xx, color="#222222", lw=1.1, label="Estimated slope")
    ax.set_xlabel(xl); ax.set_ylabel(yl.replace("Lday", "L$_{day}$"))
    ax.legend(loc="upper left", fontsize=7.6, frameon=False, handletextpad=0.6)
    FS.panel_label(ax, lab, dy=0.02)

png = os.path.join(OUT, "fig10_traffic_linkage.png")
fig.savefig(png); fig.savefig(png.replace(".png", ".pdf"))
print("→", png)
