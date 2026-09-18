# -*- coding: utf-8 -*-
"""
Paper32 — 최종 검토 4단계 C (2026-09-18, D11): 그림 8종 → 6종
  구 Fig. 5(방향) + 구 Fig. 7(증거 지도) → 새 Fig. 5 (a)(b)  [figures/Fig4_DirectionMap]
  구 Fig. 6(측정 방법) → Fig. 2(c)                          [make_fig7_geo_time.py 패널 (c)]
  구 Fig. 8(개념 틀) → Fig. 6
반영: 원고 <<FIG:>> 마커·본문 "Fig. n" 참조 · build_docx.py CAPTIONS · verify_consistency_v2.py 그림 목록 · FIGURES_README.md
"""
import os, re, sys

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
MS = os.path.join(BASE, "..", "01_논문작업", "Manuscript_KO.md")


def rep(t, a, b, n=1):
    assert t.count(a) == n, f"앵커 {t.count(a)}회(기대 {n}): {a[:70]!r}"
    return t.replace(a, b)


# ── 원고 ──
t = open(MS, encoding="utf-8").read()
t = rep(t, "<<FIG:Fig4_Direction>>", "<<FIG:Fig4_DirectionMap>>")
t = rep(t, "\n\n<<FIG:Fig5_Methods>>\n", "\n")
t = rep(t, "\n\n<<FIG:Fig3_EvidenceMap>>\n", "\n")
t = rep(t, "역방향 조합의 비중은 행태 도메인에 따라 달랐다(Fig. 5).", "역방향 조합의 비중은 행태 도메인에 따라 달랐다(Fig. 5a).")
t = rep(t, "(Fig. 6). ", "(Fig. 2c). ")
t = rep(t, "모든 조합에서 연구가 확인됐다(Fig. 7).", "모든 조합에서 연구가 확인됐다(Fig. 5b).")
t = rep(t, "Fig. 8의 개념 틀은", "Fig. 6의 개념 틀은")
assert not re.search(r"Fig\. [78]\b", t) and "Fig. 6)" not in t, "구 번호 참조가 남았다"
open(MS, "w", encoding="utf-8", newline="").write(t)
print("[원고] 마커·Fig. 참조 갱신 · 마커:", re.findall(r"<<FIG:(\w+)>>", t))

# ── 캡션 ──
p = os.path.join(BASE, "build_docx.py"); d = open(p, encoding="utf-8").read()
i, j = d.index('    "Fig3_EvidenceMap": ('), d.index('    "Fig6_Framework": (')
old_block = d[i:j]
assert '"Fig4_Direction": (' in old_block and '"Fig5_Methods": (' in old_block
new_block = (
    '    "Fig4_DirectionMap": (\n'
    '        "(a) Direction of the relationship examined, by behavioural domain. Bars show the number of "\n'
    '        "study–domain pairs classified as forward (acoustic environment to behaviour), both, or reverse "\n'
    '        "(behaviour or activity to acoustic environment or soundscape); the percentage to the right of each "\n'
    '        "bar is the share of reverse pairs among forward and reverse pairs. (b) Evidence map of behavioural "\n'
    '        "domain by sound source. Each cell gives the number of study–domain pairs that examined the "\n'
    '        "combination, with the number of pairs whose main finding was in the hypothesised direction "\n'
    '        "(Section 3.4) in parentheses; darker shading indicates more pairs. A study contributes to every "\n'
    '        "combination it examined, so cell counts do not sum to the number of included studies. "\n'
    '        "Other / unspecified = sound source not specified or outside the six categories."),\n')
d = d[:i] + new_block + d[j:]
d = rep(d, '"of the relationship examined; studies published before 2010 are combined in the first bar."),',
           '"of the relationship examined; studies published before 2010 are combined in the first bar. "\n'
           '        "(c) Behavioural measurement methods used in the included studies, by publication period. "\n'
           '        "G1 = self-report; G2 = systematic observation; G3 = sensing, GPS, video or big-data measurement "\n'
           '        "of behaviour. Studies that used more than one method are counted in each corresponding series."),')
open(p, "w", encoding="utf-8", newline="").write(d)
print("[캡션] Fig4_DirectionMap 신설 · Fig7_GeoTime (c) 추가 · 구 3건 제거")

# ── 검증 스크립트 그림 목록 ──
p = os.path.join(BASE, "verify_consistency_v2.py"); v = open(p, encoding="utf-8").read()
v = rep(v, '    figs = ["Fig1_PRISMA", "Fig2_Forest", "Fig3_EvidenceMap", "Fig4_Direction",\n'
           '            "Fig5_Methods", "Fig6_Framework", "Fig7_GeoTime", "Fig8_Quality"]\n',
           '    figs = ["Fig1_PRISMA", "Fig2_Forest", "Fig4_DirectionMap", "Fig6_Framework", "Fig7_GeoTime", "Fig8_Quality"]   # 2026-09-18 D11: 8종 → 6종\n')
v = rep(v, 'chk("Figure 8종 × PNG/PDF", not miss, ", ".join(miss) if miss else "16개 파일")',
           'chk("Figure 6종 × PNG/PDF", not miss, ", ".join(miss) if miss else "12개 파일")')
open(p, "w", encoding="utf-8", newline="").write(v)

# ── README ──
p = os.path.join(BASE, "figures", "FIGURES_README.md"); r = open(p, encoding="utf-8").read()
lines = r.split("\n")
out = []
for ln in lines:
    if ln.startswith("| **Fig3_EvidenceMap**"):
        out.append("| **Fig4_DirectionMap** | Results (3.7·3.9) | (a) 방향(forward/reverse/both) × 도메인 누적막대 + (b) 행태 도메인 × 음원 히트맵(5×7, 괄호 = 가설 방향 결과 수) | `fig_data.json`·`direction_coding_merged.csv` |")
        continue
    if ln.startswith("| **Fig4_Direction**") or ln.startswith("| **Fig5_Methods**"):
        continue
    if ln.startswith("| **Fig7_GeoTime**"):
        ln = ln.replace("국가 분포 + 연도×방향", "(a) 국가 분포 + (b) 연도×방향 + (c) 측정방법 세대 × 시기")
    out.append(ln)
r = "\n".join(out)
r = r.replace("# Paper32 — Figure 세트 (투고용, 2026-08-03)", "# Paper32 — Figure 세트 (투고용, 2026-08-03 · 2026-09-18 D11 로 8종 → 6종: 구 Fig 3·4·5 파일은 old/)")
open(p, "w", encoding="utf-8", newline="").write(r)
print("[README] 갱신 · 원고 그림 순서: Fig1 PRISMA → Fig2 Geo/Time/Methods → Fig3 Quality → Fig4 Forest → Fig5 Direction+Map → Fig6 Framework")
