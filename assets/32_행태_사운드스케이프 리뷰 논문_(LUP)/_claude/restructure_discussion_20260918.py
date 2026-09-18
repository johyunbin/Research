# -*- coding: utf-8 -*-
"""
Paper32 — 최종 검토 1e: 논의(4장)를 LUP 리뷰 관례 순서로 재배치 (2026-09-18, 사용자 결정 D6 "지금 재배치 후 검토")

관례(review/lup_review_conventions_20260917.md §4): 주요 결과 요약 → 선행연구·기전과 비교 → 함의 → 한계 → 후속 연구.
새 순서:
  4.1 Main findings and comparison with previous reviews   ← 신규 집필(요약 + [14]·[15]·[16] 비교 + 기전)
  4.2 Interpretation of the meta-analytic clusters        ← 옛 4.2 의 해석 3문단(서수 제거)
  4.3 A reciprocal evidence framework …                   ← 옛 4.1
  4.4 Strength of evidence for planning actions and implications for landscape planning (RQ4)
                                                          ← 옛 4.2 첫 문단 + Table 4 + 옛 4.3
  4.5 Methodological implications                         ← 옛 4.4 (병용 편수 22 → fig_data 값)
  4.6 Limitations                                         ← 옛 4.6
  4.7 Research agenda                                     ← 옛 4.5 (서수 나열 → 3문단)
문체 정리(메모리 feedback-manuscript-no-ai-tone): "A가 아니라 B"·"~해서는 안 된다"·서수 나열·메타 예고문 제거.
선행 리뷰 서술 근거: OpenAlex 초록(2026-09-18 조회) — [14] Zhang 2025 LUP 105463, [15] Wang 2026 Cities & Health, [16] Buxton 2021 PNAS.
수치는 ma_forest_data.json·fig_data.json·design_matrix_v2.csv 에서 읽는다. 문단 유실 0 검증 포함.
"""
import csv, json, math, os, re, sys

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
FT = os.path.join(BASE, "fulltext")
P = os.path.join(os.path.dirname(BASE), "01_논문작업", "Manuscript_KO.md")
t = open(P, encoding="utf-8").read()


def rep1(s, a, b):
    n = s.count(a)
    if n != 1:
        sys.exit(f"STOP count={n}: {a[:80]}")
    return s.replace(a, b)


def paras(s):
    return [p for p in s.split("\n\n") if p.strip()]


# ── 수치(정본에서) ──────────────────────────────────────────
fd = json.load(open(os.path.join(FT, "ma", "ma_forest_data.json"), encoding="utf-8"))
sgn = lambda x: ("+" if x >= 0 else "−") + f"{abs(x):.2f}"
g_social = sgn(fd["social"]["pooled"]["est"])
r_corr = sgn(math.tanh(fd["correlation"]["pooled"]["est"]))
fig = json.load(open(os.path.join(BASE, "figures", "fig_data.json"), encoding="utf-8"))
N = fig["n_included"]
dirs = fig["direction"] if "direction" in fig else None
multi = fig["generations"]["multi_generation_studies"]
lev = list(csv.DictReader(open(os.path.join(FT, "design_matrix_v2.csv"), encoding="utf-8-sig")))
n_lev = len(lev)
n_mod = sum(1 for r in lev if r["confidence"].strip().lower() == "moderate")
n_high = sum(1 for r in lev if r["confidence"].strip().lower() == "high")
assert n_high == 0 and n_lev == 10, (n_lev, n_high, n_mod)
# 역방향 비율: 원고 3.6 문장에서 읽어 정본과 대조
m = re.search(r"방향성 레코드 (\d+)건 중 (\d+)건\((\d+)%\)이 역방향", t)
rev_pct = m.group(3)
assert f"*g* = {g_social}" in t and f"*r* = {r_corr}" in t and f"{multi}편은 두 세대 이상" in t, "정본 수치가 원고와 다르다"
print(f"N={N} g_social={g_social} r_corr={r_corr} rev%={rev_pct} multi={multi} levers={n_lev} moderate={n_mod}")

# ── 논의 블록 분리 ───────────────────────────────────────────
a = t.index("## 4. Discussion\n")
b = t.index("## 5. Conclusions")
disc = t[a:b]
parts = re.split(r"(?m)^(### 4\.\d .+)$", disc)
pre, heads, bodies = parts[0], parts[1::2], parts[2::2]
sec = {h.split()[1]: body for h, body in zip(heads, bodies)}
assert list(sec) == ["4.1", "4.2", "4.3", "4.4", "4.5", "4.6"], list(sec)
old_paras = set(p.strip() for body in bodies for p in paras(body))

# ── 옛 4.2 분해: Table 4 도입 문단 · 해석 3문단 · Table 4 블록 ──────────────
b42 = sec["4.2"]
i = b42.index("<<LANDSCAPE>>")
interp, table4 = b42[:i], b42[i:]
p0, p1, p2, p3 = paras(interp)
assert p0.startswith("Table 4는") and p1.startswith("첫째") and p2.startswith("둘째") and p3.startswith("셋째")
p0 = rep1(p0, " 등급과 별개로, 그럴듯하지만 본 리뷰의 자료로는 지지되지 않는 해석을 피하기 위해 세 가지를 짚어 둔다.", "")
p1 = rep1(p1, "첫째, 유의한 사회적 상호작용 클러스터를 자연음을 더한 효과나 소음을 없앤 효과 중 어느 하나로만 해석하기는 어렵다.",
          "유의한 사회적 상호작용 클러스터는 자연음을 더한 효과나 소음을 없앤 효과 중 어느 하나로만 해석하기 어렵다.")
p2 = rep1(p2, "둘째, 보행속도에 관한 증거는", "보행속도에 관한 증거는")
p2 = rep1(p2, "기여 효과의 대부분은 공공공간의 음환경이 아니라 보행 중 헤드폰으로 전달한 오디오를 조작한 결과였다.",
          "기여 효과의 대부분은 보행 중 헤드폰으로 전달한 오디오를 조작한 결과였다.")
p2 = rep1(p2, "따라서 메타분석의 *k*를 환경소음이 보행을 빠르게 한다는 독립적인 반복 확인으로 해석해서는 안 된다.",
          "따라서 메타분석의 *k*를 환경소음이 보행을 빠르게 한다는 독립적인 반복 확인으로 읽기는 어렵다.")
p3 = rep1(p3, "셋째, 소리–행태 상관 클러스터는 개입 효과가 아니라 연관적 증거 기반(associative evidence base)으로 해석해야 한다.",
          "소리–행태 상관 클러스터는 연관적 증거 기반(associative evidence base)으로 해석해야 하며, 개입 효과를 뜻하지 않는다.")
p3 = rep1(p3, "(4.4절)", "(4.5절)")

# ── 옛 4.1 → 새 4.3 (개념 틀) ─────────────────────────────────
fw = sec["4.1"]
fw = rep1(fw, "본 리뷰는 Fig. 8의 개념 틀을 닫힌 인과 피드백 고리(closed causal feedback loop)를 입증한 모형이 아니라 상호적 증거 프레임워크(reciprocal evidence framework)로 제시한다.",
          "Fig. 8의 개념 틀은 문헌과 코퍼스의 증거 분포를 정리한 상호적 증거 프레임워크(reciprocal evidence framework)이며, 닫힌 인과 피드백 고리(closed causal feedback loop)를 입증한 모형은 아니다.")
fw = rep1(fw, "본 리뷰가 양방향 증거 구조(bidirectional evidence structure)라는 용어를 사용하는 것도 이 때문이다. 역방향 연구가 존재한다고 해서 특정 세팅 안에서 닫힌 인과 고리가 입증된 것은 아니다.",
          "역방향 연구가 존재한다는 것만으로 특정 세팅 안의 닫힌 인과 고리가 입증되지는 않으므로, 본 리뷰는 양방향 증거 구조(bidirectional evidence structure)라는 용어를 쓴다(1.4절).")
fw = rep1(fw, "또한 이 틀은 행태를 하나의 결과(endpoint)가 아니라 다양한 결과의 집합으로 다룬다.", "이 틀은 행태를 여러 결과의 집합으로 다룬다.")
fw = rep1(fw, "따라서 이 틀은 관계를 단순하게 도식화하는 것보다 증거의 공백을 진단하는 데 더 유용하다.",
          "이 틀의 쓸모는 관계를 도식화하는 데보다 증거의 공백을 드러내는 데 있다.")

# ── 옛 4.3 → 새 4.4 뒷부분 (계획 함의) ─────────────────────────
imp = sec["4.3"]
imp = rep1(imp, "이러한 공간에서 중요한 것은 성가심도가 규제 기준보다 낮은지가 아니라 대화가 가능한지다.",
           "이러한 공간에서는 성가심도가 규제 기준 아래인지보다 대화가 가능한지가 중요하다.")
imp = rep1(imp, "반대로 보행속도는 일반적인 설계 성과지표로 사용하지 않는 것이 좋으며, 헤드폰을 이용한 청각–운동(auditory-motor) 연구 결과를 공공공간의 음향 개입에 그대로 적용해서도 안 된다.",
           "반대로 보행속도는 일반적인 설계 성과지표로 쓰기 어려우며, 헤드폰을 이용한 청각–운동(auditory-motor) 연구 결과를 공공공간의 음향 개입에 그대로 적용하기도 어렵다.")

# ── 옛 4.4 → 새 4.5 (방법론) — 병용 편수 정본화 ─────────────────────
meth = rep1(sec["4.4"], "22편이 두 세대 이상의 방법을 함께 사용했다", f"{multi}편이 두 세대 이상의 방법을 함께 사용했다")

# ── 옛 4.5 → 새 4.7 (연구 의제) — 서수 나열 → 3문단 ───────────────────
ag = sec["4.5"]
ag = rep1(ag, "이 코퍼스는 투입 대비 효과가 큰 여섯 가지 연구 우선순위를 시사한다. 첫째, 잘 보고된 보행 현장실험 한 편만으로도",
          "이 코퍼스는 여섯 가지 연구 우선순위를 시사한다. 잘 보고된 보행 현장실험이 먼저 필요하다. 그러한 실험 한 편만으로도")
ag = rep1(ag, "중요한 설계 요소는 특수 장비가 아니라 실제 환경음의 조작, 무작위 배정, 기저 동등성과 절차의 투명한 보고, 여러 경로나 세팅에서의 반복이다.",
          "필요한 설계 요소는 실제 환경음의 조작, 무작위 배정, 기저 동등성과 절차의 투명한 보고, 여러 경로나 세팅에서의 반복이며, 특수 장비는 필요하지 않다.")
ag = rep1(ag, "둘째, 항공기 소음과 행태의 관계는", "항공기 소음과 행태의 관계도")
ag = rep1(ag, " 셋째, 설계 개입이 음향 결과를 거쳐 행태로 이어지는 과정을 함께 검증해야 한다.",
          "\n\n설계 개입이 음향 결과를 거쳐 행태로 이어지는 과정도 함께 검증해야 한다.")
ag = rep1(ag, " 넷째, 개입 효과의 지속성을 측정해야 한다.", " 개입 효과의 지속성도 측정해야 한다.")
ag = rep1(ag, " 다섯째, 역방향 관계를 예측하는 모형이 필요하다.", "\n\n역방향 관계를 예측하는 모형도 필요하다.")
ag = rep1(ag, " 여섯째, 기본 통계의 보고를 표준화해야 한다.", " 기본 통계의 보고도 표준화해야 한다.")

# ── 새 4.1 (신규 집필) ─────────────────────────────────────────
new41 = "\n\n".join([
    f"본 리뷰는 {N}편의 연구로 네 가지 연구 질문에 답했다. 음향 조건과 관찰 가능한 행태의 관계(RQ1)는 행태 도메인에 따라 증거의 형태가 달랐다. "
    f"네 메타분석 클러스터 가운데 평균 효과의 신뢰구간이 0을 배제한 것은 사회적 상호작용(*g* = {g_social})과 소리–행태 상관(*r* = {r_corr})이었고, "
    "보행속도와 체류의 합성 효과는 신뢰구간이 0을 포함했으며, 네 클러스터의 예측구간은 모두 0을 포함했다(3.4절, 3.5절). "
    f"방향성 레코드의 {rev_pct}%가 역방향이었고 공간이용·활동·사회적 행태에서는 두 방향이 대체로 균형을 이뤘다(RQ2, 3.6절). "
    "센싱 기반 측정이 늘어난 뒤에도 설문과 현장 관찰은 계속 쓰여 측정 방법의 세대는 누적됐다(RQ3, 3.7절). "
    f"코퍼스에서 도출한 {n_lev}개의 계획 레버 가운데 계획 근거 강도가 high인 것은 없었고 {n_mod}개가 moderate였다(RQ4, 4.4절).",

    "이 결과는 선행 종합과 이어지되 다른 층위를 다룬다. Zhang 등 [14]은 경관 요소와 사운드스케이프 지각의 연관을 메타분석해, 식생과 군중이 쾌적성과 가장 강하게 연관되고 "
    "교통·기능적 인공 요소는 쾌적성과 부적으로 연관되며, 사건성(eventfulness)의 가장 강한 상관 요인은 군중이라고 보고했다. 본 리뷰가 다룬 그다음 단계에서는 "
    "지각의 개선이 행태 변화로 이어진다는 가정이 부분적으로만 지지됐다. 정온하거나 자연음이 있는 조건은 더 많은 사회적 상호작용과 연관됐지만, 체류와 보행속도의 합성 효과는 "
    "신뢰구간이 0을 포함했고, 소리–행태 상관은 연관의 크기만 보여 줄 뿐 어떤 지표가 어떤 행태와 연관되는지는 특정하지 못했다(4.2절). "
    f"군중이 사건성의 가장 강한 상관 요인이라는 결과[14]는 본 코퍼스에서 역방향 증거가 {rev_pct}%를 차지한다는 점과 맞물린다. 사람의 활동은 사운드스케이프 평가의 "
    "산물이면서 그 원인이기도 하므로, 두 리뷰를 함께 보면 경관에서 지각을 거쳐 행태로 가는 연쇄와 활동에서 음환경으로 되돌아가는 경로가 같은 장소에서 동시에 작동할 수 있다.",

    "신체활동에 한정한 Wang 등 [15]의 체계적 문헌고찰은 가로 규모 연구가 교통 사운드스케이프의 보행·자전거 이용 억제 효과를 주로 보고했고 근린·도시 규모의 활동 연구는 "
    "드물다고 정리했다. 본 코퍼스는 행태 도메인을 넓힌 결과 억제 효과라는 단일한 그림을 유지하지 못했다. 보행속도와 경로 선택에서는 소음 회피에 해당하는 결과가 "
    "보고됐지만, 대규모 관찰 자료에서는 소음과 달리기 강도가 정적으로 연관됐고 정온 구역 레버(L5)의 근거 방향은 혼재했다(4.4절). 이 차이는 연구 설계와 공간 규모에 따라 "
    "소음–활동 관계의 부호가 달라질 수 있음을 뜻하며, 역인과와 맥락적 교란을 구분하지 않은 관찰 연구를 억제 효과의 증거로 읽기는 어렵다. 자연음의 건강 편익을 종합한 "
    "Buxton 등 [16]과 견주면, 본 코퍼스에서 자연음의 행태적 효과는 사회적 상호작용에서만 정량적으로 확인됐고 그마저 경쟁 소음 제거와 분리되지 않았다(4.2절). "
    "공원에서 체류시간과 회복 지각이 함께 높았다는 결과[42]는 심리적 이점이 체류로 이어질 수 있음을 시사하지만, 지각·건강 결과에서 확인된 이점을 행태 결과로 확장하려면 "
    "자연음 조건을 정온 대조 조건과 비교하는 현장실험이 필요하다.",

    "행태 연구에서 관찰된 관계 가운데 일부는 환경심리학의 설명과 방향이 같다. 소음 조건에서 낯선 사람을 돕는 행동이 줄었다는 결과[39,40]는 감각 부하가 커지면 타인의 신호에 "
    "덜 반응한다는 환경 과부하(environmental overload) 설명과 일치한다. 다만 코퍼스의 어느 연구도 이러한 기전을 매개 분석으로 검정하지 않았으므로, 이 설명은 결과를 읽는 틀이지 "
    "검증된 기전은 아니다.",
]) + "\n\n"

# ── 재조립 ───────────────────────────────────────────────
new_disc = (pre
            + "### 4.1 Main findings and comparison with previous reviews\n\n" + new41
            + "### 4.2 Interpretation of the meta-analytic clusters\n\n" + "\n\n".join([p1, p2, p3]) + "\n\n"
            + "### 4.3 A reciprocal evidence framework for soundscape and behaviour" + fw
            + "### 4.4 Strength of evidence for planning actions and implications for landscape planning (RQ4)\n\n" + p0 + "\n\n" + table4.rstrip("\n") + "\n\n"
            + imp.lstrip("\n").rstrip("\n") + "\n\n"
            + "### 4.5 Methodological implications" + meth
            + "### 4.6 Limitations" + sec["4.6"]
            + "### 4.7 Research agenda" + ag.rstrip("\n") + "\n\n")
assert new_disc.count("<<FIG:Fig6_Framework>>") == 1 and new_disc.count("<<LANDSCAPE>>") == 1
t = t[:a] + new_disc + t[b:]

# ── 결론: 개념 틀 절과 중복되는 부인 삭제 + RQ3 답 한 문장 ─────────────
t = rep1(t, "이것만으로 닫힌 인과 피드백 고리가 입증되지는 않지만, 활동과 점유가 사운드스케이프 증거의 중요한 부분이며 계획의 틀에 포함돼야 함을 보여 준다.",
         "이는 활동과 점유가 사운드스케이프 증거의 중요한 부분이며 계획의 틀에 포함돼야 함을 보여 준다. 측정 방법에서는 센싱 기반 측정이 늘어난 뒤에도 설문과 현장 관찰이 함께 쓰여 방법의 세대가 누적됐다.")

# ── 검증: 문단 유실·절 참조 ────────────────────────────────────
new_paras = set(p.strip() for p in paras(new_disc))
lost = [p for p in old_paras if p not in new_paras and not p.startswith("<<") and not p.startswith("|") and not p.startswith("**Table 4")]
print(f"편집 전 문단 {len(old_paras)} → 편집 후 {len(new_paras)} · 원문 그대로가 아닌 옛 문단 {len(lost)}개(편집한 문단이어야 함):")
for p in lost:
    print("   -", p[:70].replace("\n", " "))
body = t.split("## References")[0]
refs = sorted(set(re.findall(r"4\.\d절", body)))
print("본문 4.x절 참조:", refs)
assert "4.4절)" in body and "(4.5절)" in body
heads_now = re.findall(r"(?m)^### (4\.\d) ", t)
assert heads_now == ["4.1", "4.2", "4.3", "4.4", "4.5", "4.6", "4.7"], heads_now
open(P, "w", encoding="utf-8", newline="").write(t)
print("OK — 논의 재배치 완료")
