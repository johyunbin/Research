# -*- coding: utf-8 -*-
# TR-D 투고용 그림 재생성 (2026-09-22). 원본 figs_v2_*.py는 수정하지 않고, 소스를 읽어
# 그래프 위 보조 텍스트(통계 박스·수치 라벨·설명문)를 걷어낸 뒤 _claude/figures_trd/ 로 저장.
# 규칙: en/em dash 금지(U+2013/U+2014 → 하이픈), 제도 변경 라벨은 축 밖 상단으로.
import os, sys
import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
os.chdir(HERE)
import figstyle_v2 as FS

OUT = os.path.join(FS.ROOT, "_claude", "figures_trd")
os.makedirs(OUT, exist_ok=True)
FS.FIG = OUT

# 제도 변경 라벨: 데이터 영역을 가리지 않도록 축 위쪽 바깥에 배치
def mark_events_outside(ax, y_frac=1.0, fontsize=7.0, labels=True):
    for dstr, lab in FS.EVENTS:
        ax.axvline(pd.Timestamp(dstr), color=FS.NEUTRAL, lw=0.6, alpha=0.45, zorder=1)
    if labels:
        for dstr, lab in FS.EVENTS:
            ax.annotate(lab, (pd.Timestamp(dstr), 1.0), xycoords=("data", "axes fraction"),
                        xytext=(0, 3), textcoords="offset points", fontsize=7.0,
                        rotation=90, va="bottom", ha="center", color="#555555",
                        annotation_clip=False)
FS.mark_events = mark_events_outside

# 벡터 PDF 동시 저장(TR-D: 그래프류는 벡터 권장) — .png 저장 시 같은 이름의 .pdf도 저장
import matplotlib.figure as _mf, matplotlib.pyplot as _plt
_orig_fig_save = _mf.Figure.savefig
def _save_both(self, fname, *a, **k):
    _orig_fig_save(self, fname, *a, **k)
    if isinstance(fname, str) and fname.lower().endswith(".png"):
        k2 = {kk: vv for kk, vv in k.items() if kk != "dpi"}
        _orig_fig_save(self, fname[:-4] + ".pdf", *a, **k2)
_mf.Figure.savefig = _save_both


def run(name, subs):
    if os.environ.get("ONLY") and os.environ["ONLY"] not in name:
        return
    src = open(os.path.join(HERE, name), encoding="utf-8").read()
    for old, new in subs:
        assert old in src, f"{name}: 원문 미발견 — {old[:60]!r}"
        src = src.replace(old, new)
    src = src.replace("–", "-").replace("—", "-")
    print(f"=== {name}")
    exec(compile(src, name, "exec"), {"__name__": "__main__", "__file__": os.path.join(HERE, name)})


# Fig 1: 범례의 센서 수 표기 제거
run("figs_v2_fig1.py", [
    ('label=f"{FS.LANDUSE_LABEL[lu]} (n={len(d)})")', 'label=FS.LANDUSE_LABEL[lu])'),
])

# Fig 2: 도식 속 설명문 축약·삭제
run("figs_v2_fig2.py", [
    ('"Graded social\\ndistancing\\n(policy, 2020–2022)"', '"Graded social\\ndistancing\\n(2020-2022)"'),
    ('"dose–response β\\n(effect we estimate)"', '"dose-response β"'),
    ('ax[0].text(0.5, -0.045, "dashed = confounding and measurement artefacts removed by the design in (b)",\n'
     '           fontsize=8.2, color="#666666", ha="center")\n', ''),
    ('"contaminated by sensor offset, drift,\\nweather, city-wide trends"', '"offset, drift, weather, trends"'),
    ('"removes each sensor\'s\\ncalibration offset"', '"removes sensor offset"'),
    ('"removes weather, calendar, city trend,\\nnetwork-wide drift (all date-common)"', '"removes date-common shocks"'),
])

# Fig 3: (a) 우측 β[95% CI] 수치열, (b) 점 위 수치 라벨·설명문 삭제
run("figs_v2_fig3.py", [
    ('    star = "**" if fdr else ("*" if p < 0.05 else "")\n'
     '    axA.text(1.015, y, f"{b:+.2f} [{lo:+.2f}, {hi:+.2f}]{star}",\n'
     '             transform=axA.get_yaxis_transform(), fontsize=8.2, va="center",\n'
     '             family="Arial", color="#1A1A1A")\n', ''),
    ('axA.text(1.015, len(rows) - 0.2, "β [95% CI]", transform=axA.get_yaxis_transform(),\n'
     '         fontsize=8.2, fontweight="bold", va="bottom")\n', ''),
    ('        p = r["p_within"] if k == 0 else r["p_2way"]\n'
     '        star = "*" if p < 0.05 else " (ns)"\n'
     '        axB.annotate(f"{b:+.2f}{star}", (x, hi), textcoords="offset points", xytext=(0, 5),\n'
     '                     ha="center", fontsize=8.4, color=c)\n', ''),
    ('axB.text(-0.45, -0.42, "night-time association loses\\nsignificance under date FE\\n(day–night difference not established)",\n'
     '         fontsize=7.8, color="#555555", ha="left", va="top", linespacing=1.3)\n', ''),
])

# Fig 4: 제목 간결화(대쉬 제거), 지도 아래 중앙값 문구 삭제, 컬러바 라벨 축약
run("figs_v2_fig4.py", [
    ('"Dec 2020 — Level 2.5 + 5-person ban"', '"December 2020 (Level 2.5)"'),
    ('"Jul 2021 — Level 4 (strongest)"', '"July 2021 (Level 4)"'),
    ('"Nov 2021 — With-COVID relaxation"', '"November 2021 (relaxation)"'),
    ('"Mar 2022 — just before full lifting"', '"March 2022 (before lifting)"'),
    ('    axi.text(.5, -.035, f"city-wide median {rel.median():.2f}× baseline",\n'
     '             transform=axi.transAxes, ha="center", fontsize=7.5, color="#555555")\n', ''),
    ('cb.set_label("Daytime de-facto population relative to post-lifting baseline "\n'
     '             "(blue = emptied, red = fuller)", fontsize=9.3)',
     'cb.set_label("Daytime de-facto population / post-lifting baseline", fontsize=9.3)'),
])

# Fig 5: 범례를 그림 하단으로, 설명문 삭제 (이벤트 라벨은 mark_events_outside)
run("figs_v2_fig5.py", [
    ('ax[0].legend(loc="lower center", bbox_to_anchor=(0.5, 1.00), ncol=3, fontsize=8.5,\n'
     '             columnspacing=1.2, frameon=False, borderaxespad=0.2)', ''),
    ('plt.setp(ax[1].xaxis.get_majorticklabels(), rotation=45, ha="right")',
     'plt.setp(ax[1].xaxis.get_majorticklabels(), rotation=45, ha="right")\n'
     'fig.legend(*ax[0].get_legend_handles_labels(), loc="upper center", bbox_to_anchor=(0.5, -0.01),\n'
     '           ncol=3, fontsize=8.5, frameon=False, columnspacing=1.4)'),
    ('ax[1].text(0.012, 0.05, "shaded bands = strong-restriction periods (stringency ≥ 4)",\n'
     '           transform=ax[1].transAxes, fontsize=7.6, color="#777777")\n', ''),
])

# Fig 6: 상관계수 박스 삭제
run("figs_v2_fig6.py", [
    ('ax[0].text(0.988, 0.06, f"weekly correlation of the two differences:\\nPearson r = {r:+.2f} · Spearman ρ = {rs:+.2f}",\n'
     '           transform=ax[0].transAxes, fontsize=7.8, ha="right", color="#555555",\n'
     '           bbox=dict(boxstyle="round,pad=0.3", fc="white", ec="#CCCCCC", alpha=.9))\n', ''),
])

# Fig 7: 통계 박스·범례 n 삭제
run("figs_v2_fig7.py", [
    ('label=f"{FS.LANDUSE_LABEL[lu]} (n={len(d)})")', 'label=FS.LANDUSE_LABEL[lu])'),
    ('label="Theil–Sen (all)"', 'label="Theil-Sen fit"'),
    ('axC.legend(loc="upper left", fontsize=7.4, handletextpad=0.2, labelspacing=0.3)',
     'axC.legend(loc="upper left", fontsize=7.6, handletextpad=0.6, labelspacing=0.35)'),
    ('axC.text(0.975, 0.035,\n'
     '         f"all dongs: Spearman ρ = {rho_all:+.2f} · Theil–Sen {ts[0]:+.3f} dB/%\\n"\n'
     '         f"commercial: Pearson r = {r_p:+.2f} vs Spearman ρ = {r_s:+.2f}\\n"\n'
     '         f"(Pearson inflated by a few extreme dongs)",\n'
     '         transform=axC.transAxes, fontsize=7.4, ha="right", va="bottom", color="#444444",\n'
     '         bbox=dict(boxstyle="round,pad=0.32", fc="white", ec="#CCCCCC", alpha=.92))\n', ''),
])

# Fig 8: 드리프트 화살표 주석·오프셋 박스 삭제
run("figs_v2_fig8.py", [
    ('ax[0].annotate(f"{d23:+.1f} dB\\n(sensor drift)", xy=(2023, d23), xytext=(2022.05, -1.35),\n'
     '               fontsize=8.6, color=FS.NOISE, fontweight="bold", ha="center",\n'
     '               arrowprops=dict(arrowstyle="->", color=FS.NOISE, lw=1.2))\n', ''),
    ('ax[1].text(.04, .70, f"S-DoT reads {st.mean(offs):+.1f} dB on average\\nvs calibrated stations (n = {len(offs)})",\n'
     '           transform=ax[1].transAxes, fontsize=8.2,\n'
     '           bbox=dict(boxstyle="round,pad=0.32", fc="white", ec="#CCCCCC"))\n', ''),
])

# Fig 9: null 통계 박스 삭제, 세로선 라벨·범례의 수치 제거
run("figs_v2_fig9.py", [
    ('axL.text(.05, .84, f"null: {betas.mean():+.3f} ± {betas.std():.3f}\\ntwo-sided p = {p_perm:.3f}\\n({len(betas)} dong-level shuffles)",\n'
     '         transform=axL.transAxes, fontsize=8.2,\n'
     '         bbox=dict(boxstyle="round,pad=0.32", fc="white", ec="#CCCCCC"))\n', ''),
    ('f"actual β = {beta_hat:+.2f}"', '"observed β"'),
    ('label=f"Linear fit (β = {beta_hat:+.2f})"', 'label="Linear fit"'),
])

# Supplementary: 통계 박스 삭제
run("figs_v2_supp.py", [
    ('axm.set_title(f"{FS.LANDUSE_LABEL[lu]} dongs (n={len(sub)})", fontsize=9.6)',
     'axm.set_title(f"{FS.LANDUSE_LABEL[lu]} dongs", fontsize=9.6)'),
    ('    axs.text(.97, .04, f"Pearson r = {rp:+.2f}\\nSpearman ρ = {rs:+.2f}\\nTheil–Sen {ts[0]:+.3f} dB/%\\nn = {len(d)} dongs (≥2 sensors)",\n'
     '             transform=axs.transAxes, fontsize=7.8, ha="right", va="bottom",\n'
     '             bbox=dict(boxstyle="round,pad=0.3", fc="white", ec="#CCCCCC"))\n', ''),
    ('label="Theil–Sen")', 'label="Theil-Sen fit")'),
    ('ax[0].text(.04, .66, f"Pearson r = {rp:+.2f}\\nSpearman ρ = {rs:+.2f}\\nn = {len(ov)} pairs (≤500 m)",\n'
     '           transform=ax[0].transAxes, fontsize=8,\n'
     '           bbox=dict(boxstyle="round,pad=0.3", fc="white", ec="#CCCCCC"))\n', ''),
    ('label=f"mean {st.mean(offs):+.1f} dB")', 'label="Mean offset")'),
    ('ax[1].legend(loc="upper right", fontsize=8.4)', 'ax[1].legend(loc="upper left", fontsize=8.4)'),
    ('    axs.legend(loc="upper left", fontsize=8)', '    axs.legend(loc="lower left", fontsize=8)'),
    ('axh.text(.985, .58, f"tercile cuts:\\n{q1:.2f} / {q2:.2f}", transform=axh.transAxes,\n'
     '         fontsize=8, ha="right", va="top", bbox=dict(boxstyle="round,pad=0.3", fc="white", ec="#CCCCCC"))\n', ''),
])
print("완료 →", OUT)
