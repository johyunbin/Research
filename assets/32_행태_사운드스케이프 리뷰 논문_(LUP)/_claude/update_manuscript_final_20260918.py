# -*- coding: utf-8 -*-
"""
Paper32 — 최종 검토 4단계 (A): 결정 12건 가운데 사용자 승인분(권장안) + 기계적 정정 배치를 원고에 반영 (2026-09-18)

승인 기록: 사용자 "일단 권장대로 해"(2026-09-18) + 두 방침 — ① AI 노출 최소(방법 절 기존 한 문장 + 짧은 선언 절만; 오늘 추가한
"AI 보조 평가" 언급은 되돌림) ② 게재 리뷰 수준에 맞춘 비례적 수정.
D1 은 (a) 철회 대신 OSF 갱신본(네 클러스터 합성)과 어긋나지 않는 변형으로: 합성값은 남기되 부호 규약 의존성을 밝히고
초록·결론의 "유의한 두 결과" 병렬을 해체(탐색적 값). D2·D8(결과 방향·역방향 결과 유형 코딩)은 별도 스크립트(B).
수치는 생성 파일에서 읽는다. 치환은 정확히 1회 매칭(rep) — 실패 시 즉시 중단(부분 반영 방지).
"""
import csv, json, os, re, subprocess, sys

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
FT = os.path.join(BASE, "fulltext")
MA = os.path.join(FT, "ma")
P = os.path.join(os.path.dirname(BASE), "01_논문작업", "Manuscript_KO.md")
PY = sys.executable
t = open(P, encoding="utf-8").read()


def rep(a, b, n=1):
    global t
    c = t.count(a)
    if c != n:
        sys.exit(f"STOP count={c} (expected {n}): {a[:90]}")
    t = t.replace(a, b)


def patch_file(path, a, b):
    s = open(path, encoding="utf-8").read()
    if s.count(a) != 1:
        sys.exit(f"STOP {os.path.basename(path)} count={s.count(a)}: {a[:70]}")
    open(path, "w", encoding="utf-8", newline="").write(s.replace(a, b))


def swap_table(caption_start, gen_file):
    global t
    a = t.index(caption_start)
    a = t.index("\n| ", a) + 1
    b = t.index("\n\n", a)
    gen = open(os.path.join(FT, gen_file), encoding="utf-8").read().replace("\r\n", "\n").strip("\n")
    assert gen.startswith("| "), gen_file
    t = t[:a] + gen + t[b:]


sgn = lambda x: ("+" if x >= 0 else "−") + f"{abs(x):.2f}"
fd = json.load(open(os.path.join(MA, "ma_forest_data.json"), encoding="utf-8"))
sens = json.load(open(os.path.join(MA, "ma_sensitivity_v2_raw.json"), encoding="utf-8"))
S = {(r["cluster"], r["analysis"]): r for r in sens}
prisma = json.load(open(os.path.join(BASE, "figures", "fig_data.json"), encoding="utf-8"))["prisma"]
reg = open(os.path.join(BASE, "osf_registration_draft_EN_20260802_211715.md"), encoding="utf-8").read()
oa_raw = int(re.search(r"213 and (\d+) records", reg).group(1))          # 등록본: OpenAlex 원 회수 건수
oa_unique = prisma["supp"]["identified"]
ct_b, ct_f = prisma["ct"]["backward"], prisma["ct"]["forward"]
rec4 = S[("MA4 지각-행태 상관", "⑧ 부호 재코딩")]
de15, de2 = S[("MA3 사회적 상호작용", "⑨ 설계효과 ×1.5")], S[("MA3 사회적 상호작용", "⑨ 설계효과 ×2")]
fP, fN = S[("MA3 사회적 상호작용", "⑩ 프레임 P")], S[("MA3 사회적 상호작용", "⑩ 프레임 N")]
print(f"MA4 재코딩 r={rec4['r']:+.3f} [{rec4['r_lo']:+.3f},{rec4['r_hi']:+.3f}] p={rec4['p']:.3f} · 설계효과 {de15['est']:+.3f}/{de15['p']:.3f} {de2['est']:+.3f}/{de2['p']:.3f} · 프레임 P {fP['est']:+.3f}/{fP['p']:.3f} N {fN['est']:+.3f}/{fN['p']:.3f}")

# ══════════════════════ 제목 (D3) ══════════════════════
rep("# Soundscape and human behaviour in urban open space: a systematic review and meta-analysis of forward and reverse pathways",
    "# Soundscape and human behaviour in urban open space: a systematic review with meta-analysis and a bidirectional evidence map")

# ══════════════════════ 초록 (D-B·D1·용어) ══════════════════════
rep("음향 조건(acoustic conditions)과 도시 옥외공간의 관찰 가능한 행태 사이의 관계는 행태 도메인 전반에 걸쳐 체계적으로 종합된 적이 없다. 본 리뷰는 OSF에 사전등록한 프로토콜에 따라 체계적 문헌고찰과 메타분석을 수행했으며, 음환경에서 행태로 향하는 순방향 경로와 활동에서 음환경으로 향하는 역방향 경로를 처음부터 함께 고려했다.",
    "음환경과 도시 옥외공간의 관찰 가능한 행태 사이의 관계는 행태 도메인 전반에 걸쳐 체계적으로 종합된 적이 없다. 본 리뷰의 목적은 이 관계를 음환경에서 행태로 향하는 순방향과 활동에서 음환경으로 향하는 역방향 모두에서 종합하고, 그로부터 도출되는 계획 조치의 근거 강도를 판정하는 것이다. OSF에 사전등록한 프로토콜(osf.io/7ew8q, 별도 연구비 없음)에 따라 체계적 문헌고찰과 메타분석을 수행했으며, 역방향 연구는 등록 시점부터 적격으로 규정했다. 도시·경관 공공공간에서 음환경을 노출 또는 결과로 다루고 이동·체류·공간이용·활동·사회적 상호작용 가운데 하나 이상을 측정한 영어 동료심사 학술지 논문을 적격으로 했다.")
rep("방법론적 질은 MMAT 2018(Mixed Methods Appraisal Tool)로 평가했고, 정량 효과는 Hartung–Knapp 보정을 적용한 REML 랜덤효과 모형으로 합성했다. 네 행태 클러스터 가운데 평균 효과의 신뢰구간이 0을 배제한 것은 사회적 상호작용(*k* = 4, *g* = +0.68, 95% CI [+0.20, +1.16])과 소리–행태 상관(sound–behaviour correlation; *k* = 7, *r* = +0.36, 95% CI [+0.11, +0.57])이었다. 다만 사회적 상호작용의 유의성은 개별 연구의 제외에 민감했고, 네 클러스터 모두 95% 예측구간이 0을 포함해,",
    f"방법론적 질은 혼합연구 평가 도구(MMAT 2018)로 평가했고, 정량 효과는 소수 연구에 맞게 보정한 랜덤효과 모형으로 합성했다. 113편 가운데 17편이 네 행태 클러스터의 합성에 기여했다. 조건 대비 클러스터 가운데 평균 효과의 신뢰구간이 0을 배제한 것은 사회적 상호작용(4편, Hedges' g = +0.68, 95% 신뢰구간 +0.20에서 +1.16)뿐이었고 그 유의성은 개별 연구의 제외에 민감했으며, 소리–행태 상관 클러스터의 합성값(7편, r = +0.36)은 부호 규약에 따라 달라져 탐색적 값으로만 제시한다. 네 클러스터 모두 95% 예측구간이 0을 포함해,")
rep("방향성 레코드 208건 중 88건(42%)이 역방향이었으며, 공간이용·활동·사회적 행태에서는 두 방향이 대체로 균형을 이뤘다.",
    "연구–도메인 레코드 208건 중 88건(42%)이 역방향이었으며, 공간이용과 활동에서는 역방향 레코드가 순방향과 같거나 더 많았다.")
rep("근거로부터 도출한 열 가지 계획 조치 가운데 설계 기준으로 바로 쓸 만큼 근거가 강한 것은 없었다. 사회적 상호작용이 의도된 곳에서 기계·유지관리 소음을 통제하는 조치가 비교적 근거를 갖췄으며,",
    "근거로부터 도출한 열 가지 계획 조치 가운데 설계 기준으로 바로 쓸 만큼 근거가 강한 것은 없었고 네 조치가 moderate 등급이었다. 그 가운데 사회적 상호작용이 의도된 곳에서 기계·유지관리 소음을 통제하는 조치는 운영 단계에서 적용하기 쉽고 개입 논리가 검증 가능하며,")
rep("**Keywords**: soundscape; behaviour; urban open space; systematic review; meta-analysis; landscape planning",
    "**Keywords**: soundscape; observable behaviour; urban open space; social interaction; evidence-informed design; landscape planning")

# ══════════════════════ 1장 ══════════════════════
rep("최근에는 GPS 궤적, 스마트폰 위치 자료, 크라우드소싱 활동 기록, 영상 분석, 웨어러블 센서를 이용해 훨씬 큰 규모로 행태를 측정할 수 있게 됐다.",
    "최근에는 GPS 궤적, 스마트폰 위치 자료, 크라우드소싱 활동 기록, 영상 분석, 웨어러블 센서를 이용해 훨씬 큰 규모로 행태를 측정할 수 있게 됐다{{wogan2024,gao2025}}[49].")
rep("본 리뷰의 코퍼스에 포함된 한 도시 사운드 개입 연구는", "도시 사운드 개입을 평가한 한 연구는")
# 1.5 기존 리뷰 평가 보강(B1): [4]·[9] 를 평가 대상에 넣는다
rep("이러한 결과는 행태 연구의 배경으로서 의미가 있지만, 그것만으로 행태적 효과를 뒷받침하지는 못한다.",
    "이러한 결과는 행태 연구의 배경으로서 의미가 있지만, 그것만으로 행태적 효과를 뒷받침하지는 못한다. "
    "계획 분야에서는 Bild 등 [4]이 공공공간 이용자와 음환경의 관계를 다룬 문헌을 비판적으로 검토하고 활동 중심의 개념 틀을 제안했으나, "
    "행태 증거를 체계적으로 수집하거나 합성하지는 않았다. Zhang 등 [9]은 이론 연구 14편과 실증 연구 52편의 체계적 검토를 바탕으로 사운드스케이프와 맥락의 "
    "상호적 관계를 정리한 틀을 제시했지만, 결과변수에 관찰 가능한 행태를 두지 않았고 활동에서 음환경으로 향하는 경로를 별도로 다루지 않았다. "
    "이들 다섯 종합은 각각 신체활동, 경관–지각, 자연음–건강, 계획 개념, 맥락 이론에 자리 잡고 있어, 행태 도메인 전반과 두 방향을 함께 다룬 증거 종합은 남아 있다.")

# ══════════════════════ 2.2 ══════════════════════
rep("둘째, 옥외 또는 반옥외의 도시·경관 공공공간(공원, 가로, 광장, 수변, 옥외 캠퍼스, 주거 옥외공간, 레크리에이션 공간)을 다룬 연구로 한정했다.",
    "둘째, 옥외 또는 반옥외의 도시·경관 공공공간(공원, 가로, 광장, 수변, 옥외 캠퍼스, 주거 옥외공간, 레크리에이션 공간, 농촌 마을의 옥외 공공공간 포함)을 다룬 연구로 한정했다.")
rep("사회적 상호작용 중 하나 이상을 결과로 측정한 연구로 한정했으며, 자기보고로 측정한 행태도 포함했다.",
    "사회적 상호작용 중 하나 이상을 결과로, 역방향 연구에서는 노출로 다룬 연구로 한정했으며, 자기보고로 측정한 행태도 포함했다.")
rep("옥외 장면을 재현한 실험실·가상현실 연구는 포함하되 이들을 제외한 민감도 분석을 수행했고,",
    "옥외 장면을 재현한 실험실·가상현실 연구는 포함하되 이들을 제외한 민감도 분석을 계획했고(인용 추적 경로에서는 다른 규칙을 적용했다, 2.9절),")

# ══════════════════════ 2.3 (PRISMA-S) ══════════════════════
rep("검색 전략은 적격성이 이미 확인된 논문 5편이 모두 검색되는지 확인해 점검했다.",
    "검색 전략은 적격성이 이미 확인된 논문 5편이 모두 검색되는지 확인해 점검했으며, 사서에 의한 검색식 동료검토는 받지 않았다. 검증된 검색 필터는 쓰지 않고 언어와 문헌 유형 제한을 검색식에 직접 넣었으며, 연구 등록부는 검색하지 않았다. 중복은 DOI와 정규화한 제목으로 자동 제거한 뒤 확인했다.")
rep("데이터베이스 검색으로 포함되거나 민감도 분석용으로 분류된 84편의 참고문헌과 피인용 문헌을 OpenAlex에서 수집하는 후방·전방 인용 추적을 수행했다.",
    f"2026년 8월 선별 시점에 데이터베이스 검색으로 포함되거나 민감도 분석용으로 분류된 84편의 참고문헌과 피인용 문헌을 OpenAlex에서 수집하는 후방·전방 인용 추적(citation searching)을 수행했다(후방 {ct_b:,}건, 전방 {ct_f:,}건).")
rep("같은 개념 블록으로 구성한 검색식으로 OpenAlex를 검색하고 세 데이터베이스에 색인되지 않은 레코드를 확인했다.",
    f"같은 개념 블록으로 구성한 검색식으로 OpenAlex를 검색해(보조 색인 검색) 회수한 {oa_raw}건 가운데 세 데이터베이스에 색인되지 않은 {oa_unique}건을 확인했다. 투고 전 검색 갱신은 수행하지 않았다.")

# ══════════════════════ 2.4 (AI 노출 최소 — 재판정 κ 문장 제거) ══════════════════════
old = re.search(r" 이 추가 평가에서 포함 또는 민감도 분석용으로 판정한 연구와 판단이 갈릴 수 있는 배제 연구를 합한 \d+편은 첫 판정을 참조하지 않은 두 번째 AI 보조 평가로 다시 판정했으며, 포함 또는 민감도 분석용 대 배제의 일치율은 \d+%\(Cohen's κ = 0\.\d+\)였다\. 세 판정 범주 기준으로 결과가 갈린 \d+편은 원문을 근거로 조정했다\.", t)
assert old, "2.4 재판정 문장"
t = t.replace(old.group(0), "", 1)

# ══════════════════════ 2.7 ══════════════════════
rep("사전에 정한 우선순위(객관적 측정, 주분석, 전체표본)", "사전에 정한 우선순위(객관적 측정, 원 연구의 주요 분석, 전체표본)")
rep("표본을 공유하는 연구는 한 편만 포함했고,", "표본을 공유하는 연구는 많아야 한 편만 포함했고,")
rep("다만 참가자 수를 보고하지 않은 사회적 상호작용 연구 2편은 영상 발췌 단위를 표본 크기로 사용했다(2.9절).",
    "다만 참가자 수를 보고하지 않은 사회적 상호작용 연구 2편은 영상 발췌 단위를 표본 크기로 사용했다(2.9절). "
    "표준편차를 보고하지 않은 한 연구는 사후 검정의 *p* 값에서 *t*를 역산해 복원했고, 표본 크기를 보고하지 않은 한 상관은 보고된 신뢰구간에서 분산을 유도했다. "
    "상관 클러스터에서는 각 연구가 보고한 상관의 부호를 그대로 썼고 음향 지표와 지각 지표의 실질 방향을 하나로 통일하지 않았으므로, 실질 방향으로 재코딩한 민감도 분석을 함께 보고했다(3.5절).")
rep("연구 간 이질성은 τ²와 *I*²로 평가했고,", "연구 간 이질성은 τ²와 *I*²(고정효과 *Q* 통계량 기반)로 평가했고,")
rep("새로운 연구에서 기대되는 효과 범위를 제시하기 위해 95% 예측구간을 함께 산출했다[26].",
    "새로운 연구에서 기대되는 효과 범위를 제시하기 위해 95% 예측구간을 함께 산출했다[26]. 예측구간은 자유도 *k* − 2의 *t* 분포로 계산했고, 효과가 5개 미만인 클러스터의 합성은 탐색적(exploratory)으로 해석했으며, 오즈비에서 변환한 효과에는 소표본 보정을 적용하지 않았다.")
rep("결과의 안정성은 아홉 가지 민감도 분석으로 확인했다.",
    "결과의 안정성은 사전에 계획한 아홉 가지 민감도 분석과 검토 과정에서 추가한 세 가지(영상 발췌 단위 표본의 분산 보정, 대비 유형별 분리, 상관 부호의 재코딩)로 확인했다.")

# ══════════════════════ 2.8 판정 규칙 (D5) ══════════════════════
rep("판정에는 기여 연구 수, 연구들의 MMAT 등급 구성, 합성 결과의 신뢰구간이 0을 배제하는지 여부, 세팅의 다양성, 민감도 분석에서 결과가 유지되는지를 함께 고려했다.",
    "판정 규칙은 다음과 같다. moderate는 기여 연구가 5편 이상이고 MMAT high 등급이 2편 이상이며 근거 방향이 세팅을 가로질러 일관하고 민감도 분석에서 방향이 유지되는 경우, "
    "low는 이 조건 가운데 하나 이상을 충족하지 못하거나 근거 방향이 혼재하는 경우, very low는 기여 연구의 대부분이 MMAT low 등급이거나 합성 결과가 저품질 증거에 의존하는 경우로 정했다. "
    "high는 moderate 조건에 더해 합성 결과의 신뢰구간과 예측구간이 0을 배제하는 경우로 정했으나 해당하는 레버는 없었다. 합성 결과가 없는 레버에서는 기여 연구의 방향 일치와 세팅 다양성으로 판정했다.")

# ══════════════════════ 2.9 ══════════════════════
rep("등록한 OpenAlex 보조 검색은 2026년 8월 2일에 실행했으나, 그 결과는 인용 추적을 마친 뒤인 8월 6일에 스크리닝했다.",
    "등록한 OpenAlex 보조 색인 검색은 2026년 8월 2일에 실행했으나, 내부 점검에서 그 결과가 아직 스크리닝되지 않았음을 발견해 인용 추적을 마친 뒤인 8월 6일에 스크리닝했다. 이 지연은 포함 연구(4편)와 메타분석 기여(0편)를 바꾸지 않았다.")
rep("리뷰어가 AI 사전분류를 모두 검토했지만, 등록한 10% 표본 재스크리닝과 재추출, 효과 통계의 값별 원문 대조는 수행하지 않았다.",
    "등록한 10% 표본 재스크리닝과 재추출, 효과 통계의 값별 원문 대조, 추출 파일럿(10편), 등록한 스크리닝 도구(Rayyan)의 사용은 수행하지 않았다.")
rep("이 규칙으로 분류된 연구는 어느 메타분석에도 쓰이지 않았다. 무작위배정 연구가 2편뿐이어서 RoB 2 평가는 수행하지 않았다.",
    "이 규칙으로 분류된 연구는 어느 메타분석에도 쓰이지 않았다. 인용 추적 경로의 판정 지시에서는 행태 의도만 보고한 연구를 배제로 적었으나 실제 판정은 데이터베이스 경로와 같이 민감도 전용으로 처리했다. "
    "MMAT 범주는 추출표의 설계 라벨 대신 전문 판독으로 배정했다. 무작위배정 연구가 2편뿐이어서 RoB 2 평가는 수행하지 않았다.")
rep("사회적 상호작용 연구 2편은 영상 발췌 단위를 표본 크기로 해 주분석에 포함했다.",
    "사회적 상호작용 연구 2편은 영상 발췌 단위를 표본 크기로 해 주분석에 포함했다. 규칙이 정한 부정 대비와 긍정 대비의 분리 합성은 분리하면 어느 하위집합도 세 효과에 이르지 않아 사회적 상호작용 클러스터에서 두 대비를 함께 합성했고, 효과가 5개 미만인 클러스터에 대한 탐색적 표시는 검토 단계에서 적용했다.")
rep("보행속도 분석의 광장 배경음악 연구와 사회적 상호작용 분석의 비독립 관찰 연구는 주분석에서 제외하고,",
    "보행속도 분석의 광장 배경음악 연구(노출 정의가 다름)와 사회적 상호작용 분석의 비독립 관찰 연구는 주분석에서 제외하고,")
rep("9월 추가 연구 가운데 클러스터 정의를 충족해 주분석에 들어간 효과는 1건이었다.",
    "9월 추가 연구 가운데 클러스터 정의를 충족해 주분석에 들어간 효과는 1건[47]이었다.")
rep("등록한 고정효과 모형과의 비교와 하위그룹 분석은 수행하지 않았고, 서술 종합은 harvest plot 대신 증거 지도와 방향별 집계로 제시했다.",
    "등록한 고정효과 모형과의 비교, 하위그룹 분석, 절단·보정(trim-and-fill)은 수행하지 않았고, 등록한 SWiM 지침에 따른 서술 종합과 harvest plot 대신 증거 지도와 방향별 집계로 제시했다. "
    "등록한 RQ3의 하위 질문(측정 방법에 따라 결론이 달라지는가)은 클러스터당 효과 수가 적어 검정하지 못했고 4.5절에서 이질성의 원천으로만 논의했다.")

# ══════════════════════ 3.1 · 3.2 · 3.3 ══════════════════════
rep("현장실험 또는 자연실험(", "현장실험 또는 준실험(")
rep("휴양·탐방 공간(", "레크리에이션 공간(")
rep("| Field or natural experiment |", "| Field or quasi-experiment |")
# Table 1 Country 블록 삭제(Fig. 2a 와 중복)
a = t.index("| **Country** † | | |"); b = t.index("| **Direction of relationship** | | |")
t = t[:a] + t[b:]
rep("Study design and setting follow the study-level categories in Appendix B (Table B1);",
    "Countries are shown in Fig. 2a. Study design and setting follow the study-level categories in Appendix B (Table B1);")
# 3.3 문항별 문단 축약(Fig. 3b 와 중복)
old = re.search(r"정량 기술 연구 58편 중 표본 대표성을 충족한 연구는 .*?판단불가로 판정됐으며, 각각 1개와 [^.]*\.", t, re.S)
assert old, "3.3 문항 문단"
t = t.replace(old.group(0),
              "문항별로는 표본 대표성(정량 기술 연구·비무작위 연구), 무응답 편의, 교란 통제의 충족률이 50%에 미치지 못했고 판단불가 비중이 컸다(Fig. 3b). "
              "무작위배정 연구 2편은 무작위화 방법, 집단의 기저 동등성, 평가자 눈가림을 보고하지 않아 세 문항이 모두 판단불가로 판정됐다.", 1)

# ══════════════════════ 3.4 ══════════════════════
rep("헤드폰으로 전달한 증강 발소리를 다뤄[33] 합성에 포함되지 않았다.",
    "자기 발소리를 증강해 들려준 것이어서 노출의 구성개념이 달라[33] 합성에 포함되지 않았다.")
rep("이질성이 높았다(*I*² = 95.7%). 개별 상관계수는",
    f"이질성이 높았다(*I*² = 95.7%). 이 합성값은 각 연구가 보고한 상관의 부호를 그대로 쓴 값이며, 등가소음도와 발성 노력의 상관[43]을 실질 방향(불리한 소리가 부담이 커진 행태와 함께 나타남)으로 재코딩하면 "
    f"*r* = {sgn(rec4['r'])}(95% CI [{sgn(rec4['r_lo'])}, {sgn(rec4['r_hi'])}], *p* = {rec4['p']:.3f})로 유의하지 않았다(3.5절). 따라서 이 클러스터의 합성값은 연관의 크기를 요약하는 탐색적 값으로만 제시한다. 개별 상관계수는")

# ══════════════════════ 3.5 ══════════════════════
rep("정숙 안내판의 설치 여부를 비교한", "정온 유도 안내판의 설치 여부를 비교한")
rep("결과가 행동 기대로 측정돼 민감도 분석 전용으로 분류한 가상현실 실험실 연구를 더하면 *g* = +0.67(*p* = 0.004, *I*² = 34.1%)이었다.",
    "결과가 행동 기대로 측정돼 민감도 분석 전용으로 분류한 가상현실 실험실 연구를 더하면 *g* = +0.67(*p* = 0.004, *I*² = 34.1%)이었다. "
    f"영상 발췌 단위를 표본으로 쓴 두 연구[37,38]의 분산을 1.5배와 2배로 부풀려도 합성 효과는 유의했고(*g* = {sgn(de15['est'])}, *p* = {de15['p']:.3f}; *g* = {sgn(de2['est'])}, *p* = {de2['p']:.3f}), "
    f"자연음 대비 두 연구와 정온 대비 두 연구를 나누면 각각 *g* = {sgn(fP['est'])}(*p* = {fP['p']:.3f})와 {sgn(fN['est'])}(*p* = {fN['p']:.3f})로 효과가 2개뿐이어서 탐색적 값에 그쳤다. "
    "참가자 수를 복원할 수 없어 이 클러스터에서는 관측 단위에 따른 표본 크기 재계산을 수행하지 못했다.")
rep("소리–행태 상관 클러스터에서는 한 편씩 제외한 분석의 추정치가 *r* = +0.32에서 +0.42 사이였고, 모든 민감도 분석에서 신뢰구간이 0을 배제했다.",
    "소리–행태 상관 클러스터에서는 한 편씩 제외한 분석의 추정치가 *r* = +0.32에서 +0.42 사이였고, 사전에 계획한 민감도 분석에서는 신뢰구간이 0을 배제했다.")
rep("장소 음환경 대신 소리의 중요도나 선호를 평정한 두 연구를 더하면 *r* = +0.31이었다.",
    f"장소 음환경 대신 소리의 중요도나 선호를 평정한 두 연구를 더하면 *r* = +0.31이었다. 그러나 등가소음도와 발성 노력의 상관[43]의 부호를 실질 방향으로 재코딩하면 *r* = {sgn(rec4['r'])}(*p* = {rec4['p']:.3f})로 신뢰구간이 0을 포함했다.")
rep("옥외 장면을 실험실에서 재현한 연구는 어느 클러스터에도 기여하지 않았으므로 이를 제외한 분석은 주분석과 같았다.",
    "옥외 장면을 실험실에서 재현한 연구는 어느 클러스터에도 기여하지 않았으므로 이를 제외한 분석은 주분석과 같았고, 나머지 민감도 분석 전용 연구에는 네 클러스터에 대응하는 계산 가능한 효과가 없었다.")

# ══════════════════════ 3.6 · 3.8 (용어·판정 기준) ══════════════════════
rep("113편에서 추출한 행태 도메인 수준 레코드 248건 가운데", "113편에서 추출한 연구–도메인 레코드(study–domain record, 한 연구가 다룬 행태 도메인마다 한 건) 248건 가운데")
rep("이동(순방향 35건, 역방향 9건)과 체류(18건, 12건)에서는 순방향 레코드가 많았지만, 공간이용(27건, 28건), 활동(19건, 24건), 사회적 행태(21건, 15건)에서는 두 방향의 레코드 수가 비슷했다.",
    "이동(순방향 35건, 역방향 9건)에서는 순방향 레코드가 훨씬 많았고, 체류(18건, 12건)와 사회적 상호작용(21건, 15건)에서는 순방향이 다소 많았으며, 공간이용(27건, 28건)과 활동(19건, 24건)에서는 역방향이 순방향과 같거나 더 많았다.")
rep("세 도메인(이동, 체류, 사회적 행태)에 해당하는", "세 도메인(이동, 체류, 사회적 상호작용)에 해당하는")

# ══════════════════════ 3.9 신설 (D4): Table 4 + 도입 문단을 결과 절로 ══════════════════════
p0_start = t.index("Table 4는 코퍼스에서 도출한 열 개의 계획 레버와")
p0_end = t.index("\n\n", p0_start)
p0 = t[p0_start:p0_end]
lb = t.index("<<LANDSCAPE>>", p0_end); le = t.index("<<END LANDSCAPE>>", lb) + len("<<END LANDSCAPE>>")
block = t[lb:le]
assert "**Table 4.**" in block
t = t[:p0_start] + t[p0_end + 2:lb].lstrip("\n") + t[le:].lstrip("\n")     # 4.4 에서 제거
# 4.4 는 함의만 남는다 — 첫 문장에 3.9 포인터
rep("Table 4를 실무에 적용할 때는 효과크기보다 근거의 방어 가능성을 기준으로 판단하는 것이 적절하다.",
    "Table 4(3.9절)의 레버를 실무에 적용할 때는 효과크기보다 근거의 방어 가능성을 기준으로 판단하는 것이 적절하다.")
sec39 = ("### 3.9 Planning levers and planning evidence strength (RQ4)\n\n" + p0 + "\n\n" + block + "\n\n")
anchor = "\n---\n\n<<NOGAP>>\n\n## 4. Discussion\n"
assert t.count(anchor) == 1
t = t.replace(anchor, "\n" + sec39 + "---\n\n<<NOGAP>>\n\n## 4. Discussion\n")
rep("### 4.4 Strength of evidence for planning actions and implications for landscape planning (RQ4)", "### 4.4 Planning implications (RQ4)")
rep("계획 근거 강도가 high인 것은 없었고 4개가 moderate였다(RQ4, 4.4절).", "계획 근거 강도가 high인 것은 없었고 4개가 moderate였다(RQ4, 3.9절, Table 4).")
rep("정온 구역 레버(L5)의 근거 방향은 혼재했다(4.4절).", "정온 구역 레버(L5)의 근거 방향은 혼재했다(Table 4).")
# Table 4: L2 체류 문구, L7 방향, 검증 방법 열
rep("| Lever | Planning action | Behavioural outcome | Evidence direction | Studies | MMAT (H / M / L) | Planning evidence strength |\n|---|---|---|---|---|---|---|",
    "| Lever | Planning action | Behavioural outcome | Evidence direction | Studies | MMAT (H / M / L) | Planning evidence strength | How to test locally |\n|---|---|---|---|---|---|---|---|")
rep("Associated with greater social interaction and staying; independent contributions",
    "Associated with greater social interaction (pooled effect); the association with staying was not statistically supported; independent contributions")
TEST = {
    "L1": "Dwell time and passer-by counts in playback vs no-playback periods at the same spot (matched hours, ≥2 weeks)",
    "L2": "Before–after observation of interaction and staying with the sound feature on and off; log LAeq and source audibility",
    "L3": "Route-choice counts on quieter vs louder alternatives with concurrent LAeq (GPS or manual counts, ≥1 week)",
    "L4": "Scan-sample staying and interaction at the same location during and outside operating hours of the noise source, with LAeq",
    "L5": "Use counts and activity type on the quiet side vs the exposed side of the same space; LAeq difference logged",
    "L6": "Density, staying and interaction mapped across zoned areas before and after zoning; concurrent sound-level grid",
    "L7": "Passage-to-stop conversions and visitor totals during programmed vs unprogrammed hours; sound levels at fixed points",
    "L8": "Trajectory and detection-time observation at crossings with and without the signal (paired periods)",
    "L9": "Timed walking speed on the same segment with and without natural-sound exposure; report exposure delivery",
    "L10": "Conversation distance and self-reported vocal effort at candidate sites with concurrent LAeq",
}
for lev, how in TEST.items():
    m = re.search(rf"^\| \*\*{lev}\*\* \|.*\| \*\*(Moderate|Low|Very low)\*\* \|$", t, re.M)
    assert m, lev
    row = m.group(0)
    if lev == "L7":
        assert row.count("| promotes |") == 1
        row2 = row.replace("| promotes |", "| mixed |")
    else:
        row2 = row
    t = t.replace(row, row2 + f" {how} |", 1)
rep("Moderate = may be included in a design proposal with post-occupancy monitoring; Low = to be tested as a hypothesis and not written into a standard or guideline; Very low = no prescriptive basis at present.",
    "Moderate = may be included in a design proposal with post-occupancy monitoring; Low = to be tested as a hypothesis and not written into a standard or guideline; Very low = no prescriptive basis at present. "
    "\"How to test locally\" gives a minimum monitoring specification (behavioural indicator, concurrent acoustic measure, comparison design) for site-level verification. Lever–study assignments are listed in Appendix C.")

# ══════════════════════ 4.x ══════════════════════
rep("네 메타분석 클러스터 가운데 평균 효과의 신뢰구간이 0을 배제한 것은 사회적 상호작용(*g* = +0.68)과 소리–행태 상관(*r* = +0.36)이었고, 보행속도와 체류의 합성 효과는 신뢰구간이 0을 포함했으며,",
    "조건 대비 세 클러스터 가운데 평균 효과의 신뢰구간이 0을 배제한 것은 사회적 상호작용(*g* = +0.68)뿐이었고, 보행속도와 체류의 합성 효과는 신뢰구간이 0을 포함했으며, 소리–행태 상관 클러스터의 합성값(*r* = +0.36)은 부호 규약에 따라 유의성이 달라져 탐색적 값에 그쳤고,")
rep("방향성 레코드의 42%가 역방향이었고 공간이용·활동·사회적 행태에서는 두 방향이 대체로 균형을 이뤘다(RQ2, 3.6절).",
    "연구–도메인 레코드의 42%가 역방향이었고 공간이용과 활동에서는 역방향이 순방향과 같거나 더 많았다(RQ2, 3.6절).")
rep("공원에서 체류시간과 회복 지각이 함께 높았다는 결과[42]", "공원에서 체류시간과 회복감 지각이 함께 높았다는 결과[42]")
rep("이 클러스터의 결과는 검색 경로나 개별 연구의 제외에 따라 크게 달라지지 않았지만(3.5절),",
    "이 클러스터의 결과는 검색 경로나 개별 연구의 제외에는 둔감했지만 부호 규약에는 민감했고(3.5절),")
rep("두 경로를 모두 조절(moderate)할 수 있으며", "두 경로를 모두 조절(moderating)할 수 있으며")
rep("결과가 일치한다는 점은 연구 수(*k* = 4)만으로 판단할 때보다 더 많은 정보를 준다.",
    "결과가 일치한다는 점은 연구 수(*k* = 4)만으로 판단할 때보다 더 많은 정보를 준다. 다만 두 실험은 보도와 가로에서 약 50에서 87 dB(C)에 이르는 강한 소음을 사용했으므로 사회적 상호작용이 의도된 공간의 통상적인 조건과는 거리가 있고, 오래된 소규모 유의 결과의 선택적 생존 가능성도 배제할 수 없다.")
rep("등가소음도가 1 dB 높을수록 자기보고 발성 노력(vocal effort)이 약 0.25점 높아지는 연관이 보고됐으며[43],",
    "한 연구(측정점 29곳)에서는 등가소음도가 1 dB 높을수록 자기보고 발성 노력(vocal effort, 0–10점 척도)이 약 0.25점 높아지는 연관이 보고됐으며[43],")
rep("주거 소음 노출과 비특정 신체활동을 결합한 연구를 배제한 경계 규칙(2.4절)이", "주거지 소음 노출과 비특정 신체활동을 결합한 연구를 배제한 경계 규칙(2.4절)이")
rep("인원 밀도로 음압을 예측하는 식이 몇 가지 있지만 계수를 서로 바꿔 쓸 수는 없다.",
    "인원 밀도로 음압을 예측하는 식이 몇 가지 있지만{{meng2015,zhao2018}} 계수를 서로 바꿔 쓸 수는 없다.")
rep("공간이용, 활동, 사회적 행태에는 역방향 증거가", "공간이용, 활동, 사회적 상호작용에는 역방향 증거가")
# 4.6
rep("스크리닝과 추출은 한 명의 리뷰어가 AI 보조 결과를 검토하는 방식으로 수행했고(2.4절), 판정 일치도는 9월 추가 확보분에서 두 AI 보조 평가 사이에서만 산출했으므로 리뷰어 간 신뢰도를 나타내지는 않는다.",
    "스크리닝과 추출은 한 명의 리뷰어가 수행했고(2.4절), 리뷰어 간 판정 일치도는 산출하지 못했다.")
rep("표본을 공유한 논문 묶음이 세 개 있었으며, 각 묶음에서 많아야 한 편만 정량 합성에 포함했다.",
    "표본을 공유한 것으로 보이는 논문 묶음이 세 개 있었으며(같은 19개 도시 설문을 분석한 세 편[47]{{yu2009,yu2010}}, 같은 보행자 자료를 분석한 두 편[43], 표본 크기가 같은 두 편), 각 묶음에서 많아야 한 편만 정량 합성에 포함했다.")
rep("소리–행태 상관 클러스터는 순방향과 역방향, 음향 지표와 지각 지표를 함께 포함했다.",
    "소리–행태 상관 클러스터는 순방향과 역방향, 음향 지표와 지각 지표를 함께 포함했고 한 연구[46]는 행태 쪽 변수도 지각 평정(보행 쾌적성)이었으며, 이 클러스터에는 MMAT high 등급 연구가 없었다. 보행속도 클러스터는 기여 연구가 모두 low 등급이어서 품질에 따른 민감도 분석 자체가 불가능했다.")
rep("어느 클러스터도 사전에 정한 *k* = 10 기준에 도달하지 않아", "어느 클러스터도 사전에 정한 *k* ≥ 10 기준에 도달하지 않아")
rep("인용 추적 레코드에 적용한 제목 기준 자동 선별은 제목에 행태 어휘가 없는 적격 연구를 놓쳤을 수 있으며,",
    "적격 기준은 두 방향에 비대칭으로 적용됐다. 순방향 연구는 결과가 지각 평정뿐이면 배제했지만 역방향 연구는 결과가 사운드스케이프 평정이어도 포함했으므로, 이 규칙이 역방향 레코드의 비중을 높였을 수 있다. "
    "인용 추적 레코드에 적용한 제목 기준 자동 선별은 제목에 행태 어휘가 없는 적격 연구를 놓쳤을 수 있으며,")

# ══════════════════════ 5장 ══════════════════════
rep("평균 추정치의 신뢰구간이 0을 배제한 것은 사회적 상호작용과 소리–행태 상관뿐이었고 네 예측구간은 모두 0을 포함했다.",
    "평균 추정치의 신뢰구간이 0을 배제한 것은 사회적 상호작용뿐이었고, 소리–행태 상관의 합성값은 부호 규약에 따라 달라져 탐색적 값에 그쳤으며, 네 예측구간은 모두 0을 포함했다.")
rep("사회적 상호작용에서는 현장실험 증거가 행태적 효과를 시사했지만 그 유의성은 개별 연구의 제외에 민감했고, 소리–행태 상관 클러스터는 연관을 보여 주는 수준에 머물렀다.",
    "사회적 상호작용에서는 현장실험 증거가 행태적 효과를 시사했지만 그 유의성은 개별 연구의 제외에 민감했다.")
rep("방향성 레코드 208건 중 88건(42%)이 행태나 활동에서 음환경 또는 사운드스케이프로 향했다. 이는 활동과 점유가 사운드스케이프 증거의 중요한 부분이며 계획의 틀에 포함돼야 함을 보여 준다.",
    "연구–도메인 레코드 208건 중 88건(42%)이 행태나 활동에서 음환경 또는 사운드스케이프로 향했다. 이는 활동과 점유가 사운드스케이프 증거의 중요한 부분이며 계획의 틀에 포함돼야 함을 시사한다.")

# ══════════════════════ Declarations (D6 최소 · D10) ══════════════════════
rep("추출 자료, 품질평가 결과, 메타분석 입력 자료와 분석 코드, 프로토콜 편차 기록은 OSF 프로젝트(osf.io/7ew8q)에 공개한다.",
    "추출 자료, 품질평가 결과, 메타분석 입력 자료와 분석 코드, 프로토콜 편차 기록은 OSF 프로젝트(osf.io/kpy2t)에 두며 게재 확정 시 공개하고 DOI를 부여한다. 사전등록본은 osf.io/7ew8q에 있다.")
assert t.count("**Data availability**") == 1
da = t.index("**Data availability**"); da_end = t.index("\n\n", t.index("\n\n", da) + 2)
t = t[:da_end] + ("\n\n**Declaration of generative AI and AI-assisted technologies in the writing process**\n\n"
                  "During the preparation of this work the author used an AI-assisted tool (Claude, Anthropic) for language editing and to support literature screening as described in Section 2.4. "
                  "After using this tool, the author reviewed and edited the content as needed and takes full responsibility for the content of the publication.") + t[da_end:]

open(P, "w", encoding="utf-8", newline="").write(t)
print("본문 치환 완료")

# ══════════════════════ 파생 파일: Table 1 라벨 · Table 2 각주 · 캡션 ══════════════════════
patch_file(os.path.join(BASE, "build_tables_en.py"),
           'DES_MAP = {"field experiment": "Field or natural experiment", "quasi-experiment": "Field or natural experiment",',
           'DES_MAP = {"field experiment": "Field or quasi-experiment", "quasi-experiment": "Field or quasi-experiment",')
bm = os.path.join(BASE, "build_ma_char_table.py")
patch_file(bm, '"931": "73", "1069": "146", "14": "250", "CT0025": "80",', '"931": "73‡", "1069": "146‡", "14": "250§", "CT0025": "80§",')
patch_file(bm, '"323": "596", "665": "97", "1280": "241",', '"323": "596", "665": "97†", "1280": "241§",')
subprocess.run([PY, bm], cwd=BASE, check=True, capture_output=True)
t = open(P, encoding="utf-8").read()
swap_table("**Table 2.** Characteristics and effect sizes", "ma_char_table.md")
rep("NR = not reported; where *n* was not reported, the variance was derived from the published CI. UK = United Kingdom.",
    "NR = not reported; where *n* was not reported, the variance was derived from the published CI. ‡ = video-excerpt units (participant numbers not reported). "
    "§ = effect converted from an odds ratio with Chinn's method (no small-sample correction). † = standard deviation recovered from a reported *p* value. UK = United Kingdom.")
open(P, "w", encoding="utf-8", newline="").write(t)
bd = os.path.join(BASE, "build_docx.py")
patch_file(bd, '        "citation searching were prefiltered by an automated title-level filter before screening."),',
           '        "citation searching were prefiltered by an automated title-level filter before screening. "\n'
           '        "The other-methods column combines citation searching and the supplementary index search; the two "\n'
           '        "identification totals of 2,073 records coincide."),')
patch_file(bd, '        "Reciprocal evidence framework linking context, acoustic environment, soundscape "\n        "appraisal, and observable behaviour. ',
           '        "Reciprocal evidence framework linking context, acoustic environment, soundscape "\n        "appraisal, and observable behaviour. The figure summarises the structure of the available "\n'
           '        "evidence and does not represent a demonstrated closed causal feedback loop. ')
print("OK — 파생 파일 갱신(Table 1 라벨·Table 2 각주·캡션). 다음: insert_citations.py(NEW_REFS 4건) → build_tables_en → verify")
