# -*- coding: utf-8 -*-
"""
Paper32 — 논문 Figure 2~5 (투고용 영문 라벨, 300 dpi)

★ 이 파일에는 **데이터 수치를 절대 두지 않는다.** 전부 `figures/fig_data.json`
  (= `fig_data.py` 산출)에서 읽는다. 종전에는 효과값·집계값을 하드코딩해 두어
  정본이 갱신돼도 그림이 옛 숫자를 그렸다(Fig 5 는 102편, Fig 6 은 81편 기준이었다).

판형: Elsevier 2단 폭 190 mm ≈ 7.48 in 기준. 종횡비는 내용에 맞춰 정한다.
출력: figures/Fig2_Forest · Fig4_DirectionMap[(a) 방향 + (b) 증거 지도] (png+pdf) — 측정 방법 패널은 make_fig7_geo_time.py (c)
"""
import sys, os, json, math
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
FIG = os.path.join(BASE, "figures")
os.makedirs(FIG, exist_ok=True)
sys.path.insert(0, BASE)
import viz_theme as T
T.apply()
INK, ACC, MUT = T.INK, T.BLUE, T.AXIS

W2 = T.W_FULL      # ★ 작화 폭 = docx 삽입 폭 — 그린 글자 크기가 곧 인쇄 크기
D = json.load(open(os.path.join(FIG, "fig_data.json"), encoding="utf-8"))


def save(fig, name):
    for ext in ("png", "pdf"):
        fig.savefig(os.path.join(FIG, f"{name}.{ext}"))
    plt.close(fig)
    print(f"  {name}.png / .pdf")


# ═══════════════════ Fig 2: Forest ═══════════════════
FOREST_LABEL = {
    # ★ 2026-09-17: 일반 리뷰의 forest plot 처럼 "저자 (연도)"만 쓴다. 대비 설명은 Table 3 에 있다.
    #   저자 수 표기(1명·2명 "&"·3명 이상 "et al.")는 Crossref 저자 목록으로 확인했다
    #   (fulltext/appendix_b_crossref_all.json) — 구판 "Ba & Kang 2020"은 저자 3명이라 오기였다.
    "461": "Franěk et al. (2018)",
    "532": "Franěk et al. (2019)",
    "617": "Berkouk et al. (2020)",
    "323": "Aletta, Lepore, et al. (2016)",   # APA: 같은 해의 Aletta, Kang, & Axelsson (2016) 과 구별
    "665": "Ba et al. (2020)",
    "1280": "Fu et al. (2026)",
    "931": "Chen & Kang (2023)",
    "1069": "Chen et al. (2024)",
    "14": "Moser (1988)",
    "CT0025": "Mathews & Canon (1975)",
    "1076": "Guo et al. (2024)",
    "1221": "Zhou et al. (2026)",
    "1177": "Mansouri et al. (2025)",
    "980": "Bao et al. (2023)",
    "80": "Yu & Kang (2008)",          # 2026-09-18 추가 전문평가분 (저자 2명 — 원문 표지 Lei Yu and Jian Kang)
    "CT0126": "Montes González et al. (2023)",
    "CT0184": "Cao & Kang (2021)",
}
PANE = [("walking", "(a) Walking speed", "natural sound vs anthropogenic noise",
         "Hedges' $g$   (negative = faster under noise)"),
        ("staying", "(b) Staying / dwell time", "positive sound vs control",
         "Hedges' $g$   (positive = longer stay)"),
        ("social", "(c) Social interaction", "natural or quiet vs noise",
         "Hedges' $g$   (positive = more interaction)"),
        ("correlation", "(d) Sound–behaviour correlation", "acoustic or perceptual measure",
         "Fisher's $z$   (positive = sound measure and behaviour covary)")]
# (d) 는 back-transformed r 까지 붙어 x라벨이 길어지므로 축약형을 쓴다
FOREST_PITCH = 0.20   # 인치/행(= 14.4 pt) — 사용자 2026-09-16: 정사각형 겹침 해소


def forest_panel(ax, key, head, sub, xlab):
    """RevMan 형 패널 (사용자 2026-08-16 요청 — Zhang 2025 LUP 양식 준용):
    플롯 오른쪽에 효과 [95% CI]·랜덤효과 가중치 % 를 수치 열로 인쇄하고,
    Pooled 행 아래에 이질성(I²·Q·p)과 전체효과 p 를 한 줄로 싣는다.
    (d) 상관 패널은 z 가 아니라 **r 공간으로 표시** — 인쇄 수치와 플롯이 일치한다."""
    from scipy.stats import chi2 as _chi2
    blk = D["ma"][key]
    eff = blk["effects"]; pl = blk["pooled"]
    n = len(eff)
    as_r = bool(blk.get("back_r"))
    tf = math.tanh if as_r else (lambda v: v)

    # 랜덤효과 가중치(1/(v+τ²)) 와 이질성 Q(고정효과 가중)
    w_re = [1 / (e["var"] + pl["tau2"]) for e in eff]
    pct = [w / sum(w_re) * 100 for w in w_re]
    w_fe = [1 / e["var"] for e in eff]
    mu_fe = sum(w * e["est"] for w, e in zip(w_fe, eff)) / sum(w_fe)
    Q = sum(w * (e["est"] - mu_fe) ** 2 for w, e in zip(w_fe, eff))
    p_q = float(_chi2.sf(Q, n - 1))

    ys = list(range(n, 0, -1))
    for y, e, w in zip(ys, eff, w_re):
        se = math.sqrt(e["var"])
        lo, hi = tf(e["est"] - 1.96 * se), tf(e["est"] + 1.96 * se)
        ax.plot([lo, hi], [y, y], color=INK, lw=0.9, solid_capstyle="butt", zorder=2)
        for x in (lo, hi):
            ax.plot([x, x], [y - .12, y + .12], color=INK, lw=0.9, zorder=2)
        # 최대 변 ≈ 11 pt(s=121) < 행 간격 FOREST_PITCH(14.4 pt) — 인접 행 정사각형이 겹치지 않는다
        ax.scatter([tf(e["est"])], [y], s=16 + 105 * w / max(w_re), marker="s",
                   color=T.BLUE, zorder=3, edgecolor="white", lw=0.8)
    yD = 0.0
    ax.axhline(0.55, color=T.GRID, lw=0.8, zorder=1)
    ax.add_patch(plt.Polygon([[tf(pl["lo"]), yD], [tf(pl["est"]), yD + .3],
                              [tf(pl["hi"]), yD], [tf(pl["est"]), yD - .3]],
                             closed=True, fc=T.FRAME_POS, ec=T.FRAME_POS, zorder=4))
    ax.plot([0, 0], [yD - 0.5, n + 0.7], color=MUT, lw=0.8, ls=(0, (4, 3)), zorder=0)

    # x 범위
    xs = [tf(pl["lo"]), tf(pl["hi"])]
    for e in eff:
        se = math.sqrt(e["var"])
        xs += [tf(e["est"] - 1.96 * se), tf(e["est"] + 1.96 * se)]
    lo, hi = min(xs), max(xs)
    pad = (hi - lo) * 0.10
    ax.set_xlim(lo - pad, hi + pad)
    ax.set_ylim(-1.8, n + 1.15)   # 하단을 넓혀 이질성 행이 축선과 겹치지 않게 한다
    ax.set_yticks(ys + [yD])
    lbl = []
    for e in eff:
        s = FOREST_LABEL.get(str(e["uid"]), str(e["uid"]))
        lbl.append(s + ("  ▲" if e["route"] == "citation-tracking" else ""))
    ax.set_yticklabels(lbl + [f"Pooled  ($k$ = {pl['k']})"], fontsize=7.5)
    ax.get_yticklabels()[-1].set_color(T.FRAME_POS)
    ax.get_yticklabels()[-1].set_fontweight("bold")
    ax.tick_params(axis="y", length=0, pad=2)
    ax.tick_params(axis="x", labelsize=7.2)
    ax.xaxis.set_major_locator(plt.MaxNLocator(5))

    # ── 오른쪽 수치 열 (효과 [95% CI] · Weight %) ───────────────────
    sym = "$r$" if as_r else "$g$"
    X_EST, X_W = 1.045, 1.62               # axes 좌표 — subplots_adjust(right=)와 짝
    tr = ax.get_yaxis_transform()
    ax.text(X_EST, n + 0.85, f"{sym} [95% CI]", transform=tr, fontsize=7.2,
            color=T.INK2, va="center")
    ax.text(X_W, n + 0.85, "Weight", transform=tr, fontsize=7.2,
            color=T.INK2, va="center", ha="right")
    MINUS = lambda s: s.replace("-", "−")
    fmt_p = lambda p: "< 0.001" if p < 0.001 else f"= {p:.3f}"
    for y, e, p in zip(ys, eff, pct):
        se = math.sqrt(e["var"])
        ax.text(X_EST, y, MINUS(f"{tf(e['est']):+.2f} [{tf(e['est']-1.96*se):+.2f}, "
                f"{tf(e['est']+1.96*se):+.2f}]"), transform=tr, fontsize=7.2, va="center")
        ax.text(X_W, y, f"{p:.1f}%", transform=tr, fontsize=7.2, va="center", ha="right")
    ax.text(X_EST, yD,
            MINUS(f"{tf(pl['est']):+.2f} [{tf(pl['lo']):+.2f}, {tf(pl['hi']):+.2f}]"),
            transform=tr, fontsize=7.4, va="center", fontweight="bold", color=T.FRAME_POS)
    ax.text(X_W, yD, "100%", transform=tr, fontsize=7.2, va="center", ha="right",
            color=T.INK2)
    # 이질성·전체효과 — Pooled 행 아래 한 줄
    ax.text(0, -1.25, f"Heterogeneity: $I^2$ = {pl['I2']:.0f}%,  Q = {Q:.1f} "
            f"($p$ {fmt_p(p_q)})   ·   Overall effect: $p$ {fmt_p(pl['p'])}",
            transform=ax.get_yaxis_transform(), fontsize=6.8, color=T.INK2, va="center")

    ax.set_xlabel(xlab, fontsize=7.6, labelpad=2)
    ax.set_title(head, fontsize=9.0, loc="left", pad=5, fontweight="bold")
    for s in ("top", "right", "left"):
        ax.spines[s].set_visible(False)


def fig_forest():
    """4행 1열 + 오른쪽 수치 열. 라벨 왼쪽 여백과 수치 열 폭을 네 패널에서 고정해
    x=0 기준선과 열이 세로로 정렬된다."""
    ns = [len(D["ma"][k]["effects"]) for k, *_ in PANE]
    # 행 간격을 인치로 고정하고 패널 높이·그림 높이를 역산한다. 비율(height_ratios)로 나누면
    # 그림 높이가 고정돼 k 가 큰 패널일수록 행이 촘촘해지고 정사각형이 겹친다.
    span = [n + 2.95 for n in ns]            # forest_panel 의 ylim(-1.8, n + 1.15) 폭
    TOP, BOTTOM, GAP = 0.28, 0.44, 0.78      # 인치 — 제목·눈금·축 이름 자리
    H = sum(s * FOREST_PITCH for s in span) + GAP * (len(PANE) - 1) + TOP + BOTTOM
    fig = plt.figure(figsize=(W2, H))
    y = H - TOP
    for (key, head, sub, xlab), s in zip(PANE, span):
        h = s * FOREST_PITCH
        y -= h
        ax = fig.add_axes([0.30, y / H, 0.665 - 0.30, h / H])
        if D["ma"][key].get("back_r"):
            xlab = "Correlation $r$"
        forest_panel(ax, key, head, sub, xlab)
        y -= GAP
    # ★ 제목·부제를 그림에 넣지 않는다 — 캡션이 담당한다(저널 관행).
    save(fig, "Fig2_Forest")


# ═══════════════════ Fig 3: Evidence map ═══════════════════
def draw_evidence_map(ax):
    em = D["evidence_map"]
    M = np.array(em["cells"], float)
    norm = plt.Normalize(vmin=0, vmax=M.max())
    ax.imshow(M, cmap=T.SEQ, aspect="auto", norm=norm)
    # 7열이 되면서 라벨이 맞닿아 두 줄로 접는다
    ax.set_xticks(range(len(em["cols"])))
    ax.set_xticklabels([c.replace(" / ", " /\n").replace("Natural sounds", "Natural\nsounds")
                        .replace("General noise", "General\nnoise") for c in em["cols"]], fontsize=8)
    ax.set_yticks(range(len(em["rows"]))); ax.set_yticklabels(em["rows"], fontsize=8)
    ax.tick_params(length=0)
    ax.set_xticks(np.arange(-.5, len(em["cols"]), 1), minor=True)
    ax.set_yticks(np.arange(-.5, len(em["rows"]), 1), minor=True)
    ax.grid(which="minor", color="white", lw=1.5)
    ax.tick_params(which="minor", length=0)
    for s in ax.spines.values():
        s.set_visible(False)
    # 컬러바는 뺐다 — 모든 칸에 정확한 값이 인쇄돼 있어 중복 장식이다.
    S = np.array(em["cells_supports"], int)   # 가설 방향의 결과를 보고한 조합 수(D2) — "n (s)"
    for i in range(M.shape[0]):
        for j in range(M.shape[1]):
            v = int(M[i, j])
            ax.text(j, i, (f"{v} ({S[i, j]})" if v else "0"), ha="center", va="center", fontsize=8,
                    color=T.ink_on(T.SEQ(norm(M[i, j]))),
                    fontweight=("bold" if v == 0 else "normal"))
    ax.set_title("(b)  Evidence map: behavioural domain by sound source", fontsize=9, loc="left", pad=8, fontweight="bold")


# ═══════════════════ Fig 4: Direction ═══════════════════
def draw_direction(ax):
    d = D["direction"]
    y = np.arange(len(d["rows"]))[::-1]
    h = 0.62
    SEG = [("Forward (sound → behaviour)", d["forward"], T.BLUE),
           ("Both", d["both"], T.NEUT),
           ("Reverse (behaviour → sound)", d["reverse"], T.TERRA)]
    left = np.zeros(len(y))
    for lab, vals, col in SEG:
        ax.barh(y, vals, h, left=left, color=col, label=lab,
                edgecolor=T.SURF, linewidth=0.7)
        for yi, l0, v in zip(y, left, vals):
            if v >= 3:
                ax.text(l0 + v / 2, yi, str(v), ha="center", va="center",
                        fontsize=7.8, color=T.ink_on(col), fontweight="bold")
        left += np.array(vals, float)
    for yi, f, b, r in zip(y, d["forward"], d["both"], d["reverse"]):
        ax.text(f + b + r + 1.2, yi, f"{r / (f + r) * 100:.0f}% reverse",
                va="center", fontsize=7.5, color=T.INK2)
    ax.set_yticks(y); ax.set_yticklabels(d["rows"], fontsize=8.5)
    ax.set_xlim(0, max(a + b + c for a, b, c in
                       zip(d["forward"], d["both"], d["reverse"])) * 1.22)
    ax.set_xlabel("study–domain pairs", fontsize=8)
    ax.tick_params(length=0)
    ax.xaxis.set_visible(False)               # 값이 전부 인쇄돼 있어 눈금이 중복이다
    for s in ("top", "right", "left", "bottom"):
        ax.spines[s].set_visible(False)
    ax.legend(loc="lower left", bbox_to_anchor=(0.0, 1.0), ncol=3, fontsize=7.5,
              handlelength=1.1, columnspacing=1.5, handletextpad=0.5)
    ax.set_title("(a)  Direction of the relationship examined", fontsize=9, loc="left", pad=20, fontweight="bold")


# ★ 2026-09-18 최종 검토 D11: 방향(구 Fig. 5)과 증거 지도(구 Fig. 7)를 한 그림의 두 패널로(그림 8종 → 6종)
def fig_direction_map():
    fig, axes = plt.subplots(2, 1, figsize=(W2, 5.3), gridspec_kw={"height_ratios": [0.95, 1.1], "hspace": 0.38})
    draw_direction(axes[0]); draw_evidence_map(axes[1])
    fig.tight_layout()
    save(fig, "Fig4_DirectionMap")


if __name__ == "__main__":
    print(f"Figures → {FIG}")
    fig_forest(); fig_direction_map()
    print("완료 (Fig1·6·7·8 은 각 전용 스크립트)")
