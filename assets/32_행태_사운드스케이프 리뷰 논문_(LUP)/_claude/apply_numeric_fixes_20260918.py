# -*- coding: utf-8 -*-
"""
Paper32 — 최종 검토 2단계 결과 중 결정이 필요 없는 정정을 원고에 반영 (2026-09-18)

출처: review/numeric_check_20260918.md(①③④), referee_methods_20260918.md(M-M8), external_substitute_consistency_20260918.md(2.7↔2.9·4.2 하위그룹),
fix_ma_inputs_20260918.py 재실행 결과(ma_forest_data.json·ma_char_table.md·ma_sensitivity_table.md).
수치는 전부 생성 파일에서 읽는다(하드코딩 금지). 치환은 정확히 1회 매칭.
"""
import csv, json, os, re, sys

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
FT = os.path.join(BASE, "fulltext")
P = os.path.join(os.path.dirname(BASE), "01_논문작업", "Manuscript_KO.md")
t = open(P, encoding="utf-8").read()


def rep(a, b):
    global t
    n = t.count(a)
    if n != 1:
        sys.exit(f"STOP count={n}: {a[:80]}")
    t = t.replace(a, b)


def swap_table(caption_start, gen_file):
    global t
    a = t.index(caption_start)
    a = t.index("\n| ", a) + 1
    b = t.index("\n\n", a)
    gen = open(os.path.join(FT, gen_file), encoding="utf-8").read().replace("\r\n", "\n").strip("\n")
    assert gen.startswith("| "), gen_file
    t = t[:a] + gen + t[b:]


sgn = lambda x: ("+" if x >= 0 else "−") + f"{abs(x):.2f}"

# ── Table 2·3 재생성본 교체 ────────────────────────────────────
swap_table("**Table 2.** Characteristics and effect sizes", "ma_char_table.md")
swap_table("**Table 3.** Pooled estimates and sensitivity analyses", "ma_sensitivity_table.md")

# ── 3.4 보행속도 합성값 ─────────────────────────────────────────
fd = json.load(open(os.path.join(FT, "ma", "ma_forest_data.json"), encoding="utf-8"))
w = fd["walking"]["pooled"]
old = re.search(r"\(\*g\* = −0\.47, 95% CI \[−2\.0\d, \+1\.1\d\], \*p\* = 0\.3\d\d\), 이질성이 높았다\(\*I\*² = 8\d\.\d%\)", t)
assert old, "3.4 보행속도 문장을 찾지 못했다"
t = t.replace(old.group(0), f"(*g* = {sgn(w['est'])}, 95% CI [{sgn(w['lo'])}, {sgn(w['hi'])}], *p* = {w['p']:.3f}), 이질성이 높았다(*I*² = {w['I2']:.1f}%)", 1)

# ── 3.5 정숙 안내판 추가 행의 p ──────────────────────────────────
sens = open(os.path.join(FT, "ma_sensitivity_table.md"), encoding="utf-8").read()
m = re.search(r"\| Adding quiet-signage study \| \d+ \| (−?\d\.\d\d) \[[^\]]+\] \| — \| (0\.\d\d\d) \|", sens)
assert m, "Table 3 quiet-signage 행"
old = re.search(r"탐방로 연구를 보행속도 클러스터에 더하면 \*g\* = −0\.\d\d\(\*p\* = 0\.\d\d\d\)였다\.", t)
assert old
t = t.replace(old.group(0), f"탐방로 연구를 보행속도 클러스터에 더하면 *g* = {m.group(1)}(*p* = {m.group(2)})였다.", 1)

# ── 3.2 참가자 수 중앙값(분류기 정정 후 facts) ─────────────────────
facts = open(os.path.join(FT, "manuscript_facts.md"), encoding="utf-8").read()
n_part = int(re.search(r"참가자 단위 보고\*\* = (\d+)편", facts).group(1))
n_non = int(re.search(r"비참가자 단위 (\d+)편", facts).group(1))
n_nr = int(re.search(r"미보고/파싱불가 (\d+)편", facts).group(1))
med = int(re.search(r"참가자 수 중앙값\*\* = (\d+)", facts).group(1))
q1, q3 = re.search(r"\*\*IQR\*\* = (\d+) – (\d+)", facts).groups()
assert n_part + n_non + n_nr == 113
old = re.search(r"참가자 수를 보고한 \d+편의 중앙값은 \d+명\(IQR \d+–\d+\)이었다\. (\d+)편은 가로 구간, GPS 궤적, 스트리트뷰 표본점처럼 참가자가 아닌 단위로 표본을 보고했고 가장 큰 표본은 자전거 통행 81,403건이었으며, 나머지 (\d+)편은", t)
assert old, "3.2 표본 문장"
t = t.replace(old.group(0), f"참가자 수를 보고한 {n_part}편의 중앙값은 {med}명(IQR {q1}–{q3})이었다. {n_non}편은 가로 구간, GPS 궤적, 스트리트뷰 표본점처럼 참가자가 아닌 단위로 표본을 보고했고 가장 큰 표본은 자전거 통행 81,403건이었으며, 나머지 {n_nr}편은", 1)
print(f"3.2 표본: 참가자 {n_part}편 중앙값 {med}(IQR {q1}–{q3}) · 비참가자 {n_non} · 미보고 {n_nr}")

# ── 2.7 ↔ 2.9 모순(보정 오즈비 변환은 규칙 밖의 사후 적용) ────────────────────
rep("2 × 2 빈도로 보고된 결과와 로지스틱 회귀의 보정 오즈비는 Chinn의 방법으로 *d*로 변환했으며[23]",
    "2 × 2 빈도로 보고된 결과는 Chinn의 방법으로 *d*로 변환했고[23], 한 연구의 로지스틱 회귀 보정 오즈비에도 같은 변환을 적용했으며(2.9절)")

# ── 4.2 사후 기술 비교 ↔ 2.7 "하위그룹 미수행" ───────────────────────
rep("네 효과를 노출 유형으로 나누면 평균이 거의 같았고(자연음 +0.76, 기계 소음 +0.75)",
    "네 효과를 노출 유형으로 나눠 본 사후 기술 비교에서는 단순 평균이 거의 같았고(자연음 +0.76, 기계 소음 +0.75; 사전 계획에 없던 기술이며 하위그룹 분석은 아니다)")

# ── 4.6 미확보 11건 ↔ Fig. 1 13건 ──────────────────────────────
rep("또한 전문 확보 대상 283건 가운데 11건은 구독 전용이거나 원문을 찾지 못해 평가하지 못했다(데이터베이스 경로 6건, 인용 추적 5건).",
    "또한 전문 확보 대상 283건 가운데 11건은 구독 전용이거나 원문을 찾지 못해 평가하지 못했다(데이터베이스 경로 6건, 인용 추적 5건). "
    "보조 검색 경로의 2건은 확보 전에 학술지 논문이 아닌 것으로 확인돼 제외했으며, Fig. 1에서는 이를 미확보에 합산했다.")

# ── 3.1 9월 재확보분의 평가 결과 ──────────────────────────────────
vs = []
for tag in ("", "_b"):
    vs += list(csv.DictReader(open(os.path.join(FT, f"newft_final{tag}", "verdict.csv"), encoding="utf-8-sig")))
n_sep = len(vs); n_inc = sum(v["verdict"] == "FINAL_INCLUDE" for v in vs)
n_sen = sum(v["verdict"] == "SENS_ONLY" for v in vs); n_exc = sum(v["verdict"] == "FINAL_EXCLUDE" for v in vs)
assert n_inc + n_sen + n_exc == n_sep
rep("분석 대상은 122편이다. 선별 과정은 Fig. 1에 제시했다.",
    f"분석 대상은 122편이다. 8월 선별에서 확보하지 못했다가 9월에 다시 확보한 {n_sep}건은 같은 기준으로 평가해 {n_inc}건을 포함하고 "
    f"{n_sen}건을 민감도 분석용으로 분류했으며 {n_exc}건을 배제했다(2.4절); 위 수치는 이를 반영한 최종값이다. 선별 과정은 Fig. 1에 제시했다.")

open(P, "w", encoding="utf-8", newline="").write(t)

# ── design_matrix L9 의 MA1 요약값 ──────────────────────────────
dm = os.path.join(FT, "design_matrix_v2.csv")
rows = list(csv.DictReader(open(dm, encoding="utf-8-sig")))
new = (f"MA1 k={w['k']}, g={w['est']:+.3f} (95% CI {w['lo']:+.3f}~{w['hi']:+.3f}, p={w['p']:.3f}, CI 0 포함, I2={w['I2']:.1f}%)")
hit = 0
for r in rows:
    m2 = re.search(r"MA1 k=3, g=[-+]\d\.\d{3} \(95% CI [-+]\d\.\d{3}~[-+]\d\.\d{3}, p=0\.\d{3}, CI 0 포함, I2=\d+\.\d%\)", r["effect_summary"])
    if m2:
        r["effect_summary"] = r["effect_summary"].replace(m2.group(0), new); hit += 1
assert hit == 1, hit
with open(dm, "w", newline="", encoding="utf-8-sig") as f:
    wri = csv.DictWriter(f, fieldnames=list(rows[0].keys())); wri.writeheader(); wri.writerows(rows)
print("OK — 정정 반영(Table 2·3, 3.4, 3.5, 3.2, 2.7, 4.2, 4.6, 3.1, design_matrix L9)")
