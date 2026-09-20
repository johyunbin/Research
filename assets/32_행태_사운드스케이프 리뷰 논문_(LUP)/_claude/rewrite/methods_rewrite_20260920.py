# -*- coding: utf-8 -*-
"""
Paper32 — 2장 Methods 재작성 (2026-09-20, 사용자 지적)

지적: "2.1 은 자동 제목 필터를 썼고, 뭐를 했고 … 하는 식으로 OSF 기록을 시간순으로 옮긴 보고서·일기장 같다.
예시 LUP 리뷰들은 OSF 링크만 간단히 달고, 전체적인 의미와 수행 내용을 정리한 개요로 쓴다."
예시 두 편(S0169204624000707 · S0169204625002051)의 방법 절: 등록·보고 지침은 두세 문장, 소절마다 기준과 절차를 정리해 서술,
건수는 결과 절과 PRISMA 그림으로, 프로토콜에서 벗어난 점은 사유와 함께 해당 소절에서 한 문장으로.

바꾼 방식
  · 2.1: 편차를 시간순으로 나열하던 문단을 없애고 ① 등록·보고 지침·종합의 세 갈래(개요) ② 등록본 대비 바뀐 점을
    성격별로 묶은 세 문장 + 공개 갱신 기록 안내로 바꿨다. 코드 검토의 오류 네 건·9월 재분류 같은 작업 이력은 OSF 기록에만 둔다.
  · 2.2: 적격 기준을 세팅·노출·결과·연구 유형의 틀로 정리. 2.3: 검색 건수(413·1,660·873·352)는 뺐다(3.1절·Fig. 1 에 있음).
  · 2.4: 선별 규칙을 '두 가지 규칙'으로 묶고, 재선별은 목적(판정의 안정성)부터 서술. 2.5: 무작위 연구에 별도 도구를 쓰지 않은 사유 한 문장.
  · 2.6: 대비를 함께 합성한 사유·하위그룹 분석을 하지 않은 사유를 해당 자리로 옮기고, '사전 계획 아홉 가지 + 검토 중 세 가지' 같은
    작업 이력 표현을 분석의 종류로 바꿨다. 2.7: 결과 문장("해당하는 레버는 없었다")은 3.7절에 이미 있어 뺐다.
문단 수와 줄 위치가 그대로라 영문 단위 ID(U<줄번호>)는 바뀌지 않는다.
사용: python rewrite/methods_rewrite_20260920.py  →  translation/split_units.py · assemble_en.py · verify_en_sync.py
"""
import os, sys, json

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
KO_MD = os.path.join(BASE, "..", "01_논문작업", "Manuscript_KO.md")
ENP = os.path.join(BASE, "translation", "en_part_1.json")

NEW = {
    "U0061": {
        "old_head": "본 리뷰는 PRISMA 2020 성명(Page et al., 2021)에 따라 수행하고 보고했다.",
        "ko": "본 리뷰의 프로토콜은 스크리닝을 시작하기 전에 OSF Registries에 사전등록했으며(osf.io/7ew8q), 보고는 PRISMA 2020 성명(Page et al., 2021)을 따랐다. 종합은 세 갈래다. 포함 연구 전체에 걸친 결과 방향의 집계, 비교 가능한 효과가 충분한 결과의 랜덤효과 메타분석, 포함 연구에서 도출한 계획 레버별 근거 강도의 판정이다.",
        "en": "The protocol was preregistered with OSF Registries before screening began (osf.io/7ew8q), and reporting follows the PRISMA 2020 statement (Page et al., 2021). The synthesis has three parts: a tally of the direction of the reported findings across all included studies, random-effects meta-analysis of the outcomes with enough comparable effects, and a rating of how strongly the evidence supports each planning lever derived from the included studies.",
    },
    "U0063": {
        "old_head": "프로토콜에서 벗어난 사항 가운데 해석에 영향을 주는 것은 다음과 같다.",
        "ko": "등록한 프로토콜은 보행속도와 체류의 메타분석을 예상했고, 사회적 상호작용과 소리–행태 상관의 두 클러스터는 비교 가능한 효과가 충분히 확인되면서 구성했다. 결과 방향의 집계와 계획 근거 강도 판정은 등록한 종합 계획에 추가한 부분이며, 일부 표본의 재추출, 하위그룹 분석, 무작위 연구를 위한 별도의 비뚤림 위험 도구처럼 등록했으나 수행하지 않은 절차도 있다. 이러한 변경과 그 사유는 2026년 9월의 등록본 갱신 기록에 있으며, 해석에 영향을 주는 사항은 4.5절에서 다룬다.",
        "en": "The registered protocol anticipated meta-analysis of walking speed and staying, and clusters for social interaction and for sound–behaviour correlations were formed once enough comparable effects had been identified. The direction tally and the planning evidence strength rating were added to the registered synthesis plan, and some registered procedures, among them re-extraction of a subsample, subgroup analyses and a separate risk-of-bias tool for randomised studies, were not carried out. These amendments and the reasons for them are recorded in the updates made to the registration in September 2026, and those bearing on interpretation are taken up in Section 4.5.",
    },
    "U0067": {
        "old_head": "사람을 대상으로 하고, 공원·가로·광장 같은 옥외 또는 반옥외의",
        "ko": "적격 기준은 세팅, 노출, 결과, 연구 유형의 네 요소로 정했다. 세팅은 공원, 가로, 광장처럼 사람이 이용하는 옥외 또는 반옥외의 도시·경관 공공공간이다. 노출은 소음, 자연음, 음악, 사운드스케이프를 포함한 음환경이며, 결과는 이동(보행속도, 경로), 체류, 공간이용, 활동, 사회적 상호작용 가운데 하나 이상의 관찰 가능한 행태로, 자기보고로 측정한 행태도 포함했다. 행태와 활동이 음환경이나 사운드스케이프에 미치는 영향을 다룬 역방향 연구는 행태를 노출로 보아 같은 기준으로 포함했다(1절). 연구 유형은 사람을 대상으로 한, 영어로 게재된 동료심사 학술지의 실증 연구로 한정했다. 동물 행태 연구, 실내·차량·병원·직장 환경의 연구, 지각·선호·성가심도·회복감·생리반응만 보고한 연구는 제외했다. 옥외 장면을 재현한 실험실·가상현실 연구는 포함하되 이들을 제외한 민감도 분석을 미리 계획했고, 행태 의도만을 결과로 보고한 연구는 민감도 분석에만 사용했다.",
        "en": "Eligibility was defined by setting, exposure, outcome and study type. The setting was an outdoor or semi-outdoor urban or landscape public space used by people, such as a park, street or square. The exposure was the acoustic environment, including noise, natural sounds, music and the soundscape, and the outcome was at least one form of observable behaviour, namely movement (walking speed, route), staying, space use, activity or social interaction, with self-reported behaviour included. Reverse-direction studies, in which behaviour and activity are treated as influences on the acoustic environment or the soundscape, were eligible on the same terms with behaviour as the exposure (Section 1). Study type was limited to empirical studies of people published in English-language peer-reviewed journals. Studies of animal behaviour, of indoor, in-vehicle, hospital or workplace settings, and of perception, preference, annoyance, perceived restoration or physiological responses alone were excluded. Laboratory and virtual-reality studies reproducing outdoor scenes were included, with a sensitivity analysis excluding them planned in advance, and studies reporting only behavioural intention were used only in sensitivity analyses.",
    },
    "U0071": {
        "old_head": "2026년 8월 2일에 Web of Science Core Collection, Scopus, PubMed를 검색했다.",
        "ko": "2026년 8월 2일에 Web of Science Core Collection, Scopus, PubMed를 출판 기간의 제한 없이 검색했다. 검색식은 음환경, 행태, 도시 옥외 세팅의 세 개념 블록을 AND로 결합했으며, 데이터베이스별 검색식은 Supplementary Table S1에 제시했다. 검색 범위는 두 가지 보조 검색으로 넓혔다. 데이터베이스 검색에서 포함했거나 민감도 분석용으로 남긴 연구의 참고문헌과 피인용 문헌을 OpenAlex에서 추적했고, Web of Science나 Scopus보다 넓은 범위의 문헌을 색인하는 OpenAlex(Culbert et al., 2025) 자체도 같은 개념 블록으로 구성한 검색식으로 검색했다. 두 보조 검색은 2026년 8월에 수행했다. 출처별 검색 결과는 Fig. 1에 제시했다.",
        "en": "Web of Science Core Collection, Scopus and PubMed were searched on 2 August 2026, with no limit on publication period. The search strings combined with AND three concept blocks covering the acoustic environment, behaviour and urban outdoor settings, and the string used in each database is given in Supplementary Table S1. Two supplementary searches broadened coverage. The references and citing documents of the studies included, or held for sensitivity analysis, from the database search were traced in OpenAlex, and OpenAlex itself, which indexes a broader range of literature than Web of Science or Scopus (Culbert et al., 2025), was searched with a string built from the same concept blocks. Both supplementary searches were run in August 2026. The yield of each source is shown in Fig. 1.",
    },
    "U0075": {
        "old_head": "스크리닝과 자료 추출은 AI 보조 결과를 한 명의 리뷰어가 전건 검토해 확정하는 방식으로 수행했다.",
        "ko": "스크리닝과 자료 추출은 AI 보조 결과를 한 명의 리뷰어가 전건 검토해 확정하는 방식으로 수행했다. 중복을 제거한 레코드를 제목과 초록으로 선별하고, 적격 가능성이 있는 레코드는 전문을 검토했다. 제목과 초록 선별에는 두 가지 규칙을 두었다. 행태 결과를 측정하고도 초록에는 지각 결과만 보고한 연구가 많아, 제목과 초록만으로 판단하기 어려운 레코드는 전문 검토로 넘겼다. 인용 추적 레코드는 수가 많고 주제와 무관한 문헌이 대부분이어서, 세 개념 블록 가운데 두 개 이상에 해당하는 용어가 제목에 있고 동물 음향 연구가 아닌 레코드를 자동으로 선별해 스크리닝했다. 전문 검토에서 반복해 나타난 경계 사례는 판정 규칙을 정해 해당 레코드 전체에 같게 적용했다. 판정의 안정성은 등록한 대로 선별한 1,316건의 10%(132건)를 무작위로 추출해, 분석을 마친 뒤 같은 리뷰어가 원 판정을 모르는 상태에서 다시 선별하는 방법으로 확인했고, 전문 검토로 넘길지 여부의 일치도를 Cohen의 κ와 유병률·편향 보정 κ(PABAK)로 나타냈다.",
        "en": "Screening and data extraction were performed by a single reviewer who verified AI-assisted outputs in full. After duplicates were removed, records were screened on title and abstract, and the full texts of potentially eligible records were assessed. Two rules governed title and abstract screening. Because many studies measured behavioural outcomes but reported only perceptual ones in the abstract, records that could not be judged from the title and abstract were carried forward to full-text assessment. Records from citation searching, numerous and mostly off-topic, were filtered automatically on title, and only those whose titles contained terms from at least two of the three concept blocks and were not animal acoustics studies were screened. Boundary cases recurring at full text were settled by rules applied uniformly to all the records concerned. As registered, the stability of the decisions was checked by screening a random 10% of the 1,316 screened records (132 records) again, by the same reviewer blind to the original decisions and after the analyses were complete, and agreement on carrying a record forward was expressed as Cohen's κ and the prevalence- and bias-adjusted kappa (PABAK).",
    },
    "U0079": {
        "old_head": "표준화된 양식으로 국가, 세팅, 연구 설계, 표본 크기, 노출, 방향, 주요 결과, 효과 통계를 기록했다.",
        "ko": "표준화된 양식으로 국가, 세팅, 연구 설계, 표본 크기, 노출, 방향, 주요 결과, 효과 통계를 추출했다. 행태 결과는 이동, 체류, 공간이용, 활동, 사회적 상호작용의 다섯 도메인으로 분류했고, 여러 도메인에 해당하는 연구는 각 도메인에 모두 포함해 연구–도메인 조합을 집계 단위로 삼았다. 방향은 순방향, 역방향, 양방향으로 코딩해 연구 단위와 조합 단위로 집계했다. 행태 측정 방법은 자기보고(G1), 체계적 관찰(G2), 센서·GPS·영상·빅데이터 측정(G3)으로, 증거 지도를 위한 음원은 교통, 일반 소음, 자연음, 음악·부가음, 사람·군중, 항공기, 기타로 분류했다.",
        "en": "A standardised form was used to extract country, setting, design, sample size, exposure, direction, main findings and effect statistics. Behavioural outcomes were classified into five domains, movement, staying, space use, activity and social interaction, and a study was counted in each domain it covered, so that study–domain pairs became the unit of tabulation. Direction was coded as forward, reverse or both and tallied by study and by pair. Behavioural measurement methods were classified as self-report (G1), systematic observation (G2) and sensor, GPS, video or big-data measurement (G3), and sound sources, for the evidence map, as traffic, general noise, natural sounds, music and added sound, people and crowds, aircraft and other.",
    },
    "U0081": {
        "old_head": "각 연구의 방법론적 질은 Mixed Methods Appraisal Tool(MMAT) 2018로 평가했으며(Hong et al., 2018),",
        "ko": "각 연구의 방법론적 질은 같은 리뷰어가 Mixed Methods Appraisal Tool(MMAT) 2018로 평가했으며(Hong et al., 2018), 이 도구는 다섯 가지 연구 범주마다 다섯 문항을 적용한다. 각 문항은 충족, 미충족, 판단불가로 판정하고 범주는 전문을 검토해 배정했으며, 충족 문항이 4~5개인 연구는 high, 3개는 moderate, 0~2개는 low로 분류했다. 무작위 실험은 두 편뿐이어서 별도의 비뚤림 위험 도구를 적용하지 않고 MMAT의 무작위 연구 문항으로 평가했다. 품질 등급은 포함 여부를 결정하지 않았고 민감도 분석에 들어갔다.",
        "en": "The methodological quality of each study was appraised by the same reviewer with the Mixed Methods Appraisal Tool (MMAT) 2018 (Hong et al., 2018), which applies five items to each of five study categories. Each item was judged yes, no or can't tell, categories were assigned by reading the full text, and studies meeting 4–5 items were rated high, 3 moderate and 0–2 low. As only two randomised experiments were identified, no separate risk-of-bias tool was applied and they were appraised with the MMAT items for randomised studies. Quality ratings did not determine inclusion but entered the sensitivity analyses.",
    },
    "U0087": {
        "old_head": "같은 결과를 같은 대비 방식으로 다룬 독립 효과가 세 개 이상일 때 메타분석을 수행했다.",
        "ko": "같은 결과를 같은 대비 방식으로 다룬 독립 효과가 세 개 이상일 때 메타분석을 수행했다. 집단 간 비교는 Hedges' *g*로 산출했고(Hedges, 1981), 2 × 2 빈도와 보정 오즈비 하나는 Chinn의 방법으로 *d*로 변환했으며(Chinn, 2000), 상관계수는 Fisher's *z*로 변환해 *r*로 제시한다. 한 연구가 여러 효과를 제공하면 사전에 정한 우선순위에 따라 하나를 선택했고, 같은 순위의 효과는 효과 간 상관을 0.5로 가정해 합성했다. 표본을 공유하는 연구는 많아야 한 편만 포함했고, 표본 크기는 관측 수 대신 참가자 수로 했으나 영상 발췌 단위를 쓴 두 연구는 예외였다. 유리한 소리와 소음의 대비, 정온과 소음의 대비는 따로 나누면 어느 쪽도 세 효과에 이르지 않아 한 클러스터 안에서 함께 합성했다. 상관 클러스터에서는 보고된 부호를 실질 방향으로 통일하지 않고 그대로 두었으며, 부호를 재코딩한 민감도 분석을 함께 보고한다(3.4절).",
        "en": "Meta-analysis was performed when at least three independent effects addressed the same outcome with the same type of contrast. Between-group comparisons were expressed as Hedges' *g* (Hedges, 1981), 2 × 2 frequencies and one adjusted odds ratio converted to *d* with Chinn's method (Chinn, 2000), and correlations converted to Fisher's *z* and presented as *r*. When a study contributed several effects, one was selected by a prespecified priority order, and effects of equal priority were combined assuming a correlation of 0.5. Where studies shared a sample at most one was included, and sample size was the number of participants rather than observations, except in two studies using video-excerpt units. Contrasts of a favourable sound against noise and of quiet against noise were pooled in one cluster, since neither subset reached three effects. In the correlation cluster reported signs were retained rather than harmonised, with a sign-recoded sensitivity analysis alongside (Section 3.4).",
    },
    "U0089": {
        "old_head": "효과는 REML 랜덤효과 모형으로 합성하고 Hartung–Knapp 보정을 적용했다(Hartung & Knapp, 2001).",
        "ko": "효과는 REML 랜덤효과 모형으로 합성하고 Hartung–Knapp 보정을 적용했다(Hartung & Knapp, 2001). 이질성은 τ²와 *I*²로 평가해 값이 25%, 50%, 75% 이상이면 각각 낮은, 중간, 높은 이질성으로 읽었고(Higgins et al., 2003), 95% 예측구간은 자유도 *k* − 2의 *t* 분포로 산출했다(Higgins et al., 2009). 효과가 다섯 개 미만인 클러스터의 합성값은 탐색적으로 읽었다. 결과의 안정성은 한 연구씩 제외하는 분석과, 연구의 질, 표본 크기의 정의와 설계효과 보정, 복원한 입력값, 문헌 확보 경로, 클러스터 구성을 바꾼 민감도 분석으로 확인했다(3.4절). 계획했던 하위그룹 분석은 클러스터당 효과가 많아야 일곱 개여서 수행하지 않았고, 출판편향은 *k* ≥ 10인 경우에만 평가하기로 했다(Sterne et al., 2011). 표준편차 하나는 *p* 값에서, 분산 하나는 보고된 신뢰구간에서 복원했다. 분석은 Python 3.13(NumPy 2.2, SciPy 1.17)으로 수행했고 유의수준은 양측 *p* < 0.05로 했다.",
        "en": "Effects were pooled with REML random-effects models and the Hartung–Knapp adjustment (Hartung & Knapp, 2001). Heterogeneity was assessed with τ² and *I*², values at or above 25%, 50% and 75% read as low, moderate and high (Higgins et al., 2003), and 95% prediction intervals came from a *t* distribution with *k* − 2 degrees of freedom (Higgins et al., 2009). Pooled estimates from fewer than five effects were read as exploratory. Robustness was examined with leave-one-out analyses and with sensitivity analyses that varied study quality, the definition of sample size and design-effect inflation, reconstructed inputs, the retrieval route and cluster membership (Section 3.4). The planned subgroup analyses were not run, no cluster holding more than seven effects, and publication bias was to be assessed only when *k* ≥ 10 (Sterne et al., 2011). One standard deviation was recovered from a reported *p* value and one variance from a published confidence interval. Analyses used Python 3.13 (NumPy 2.2, SciPy 1.17), with two-sided *p* < 0.05.",
    },
    "U0103": {
        "old_head": "판정의 안정성은 풀에서 무작위로 추출한 10%",
        "ko": "판정의 안정성 점검(2.4절)에서 전문 검토로 넘길지 여부의 일치율은 91.7%였다(κ = 0.62, 95% 신뢰구간 0.41에서 0.84, PABAK = 0.83). 불일치 11건은 모두 처음에 전문 검토로 넘겼다가 두 번째에 배제된 레코드였다.",
        "en": "In the stability check (Section 2.4), agreement on carrying a record forward to full-text assessment was 91.7% (κ = 0.62, 95% confidence interval 0.41 to 0.84, PABAK = 0.83). All 11 disagreements were records carried forward at the first pass and excluded at the second.",
    },
    "U0093": {
        "old_head": "포함 연구에서 조작되거나 측정된 노출은 설계자나 운영자가 바꿀 수 있는 조치, 곧 계획 레버로 묶었다.",
        "ko": "포함 연구에서 조작되거나 측정된 노출은 설계자나 운영자가 바꿀 수 있는 조치, 곧 계획 레버로 묶었다. 소음 수준이 높다는 것은 상태이고, 환기 설비를 옮기는 것은 레버다. 각 레버에는 계획 근거 강도를 네 수준으로 부여했다. moderate는 기여 연구가 다섯 편 이상이고 그 가운데 두 편 이상이 MMAT high 등급이며 근거 방향이 세팅과 민감도 분석에서 일관한 경우, low는 이 조건 가운데 하나를 충족하지 못하거나 근거 방향이 혼재하는 경우, very low는 대부분이 MMAT low 등급인 경우로 정했다. high는 여기에 더해 합성 결과의 신뢰구간과 예측구간이 0을 배제하는 경우로 정했다. 이는 계획을 위한 실용적 판단이며 GRADE와 같은 검증된 증거 확실성 평가 체계는 아니다.",
        "en": "Exposures manipulated or measured in the included studies were grouped into planning levers, actions a designer or operator can change. A high noise level is a condition; relocating ventilation equipment is a lever. Each lever received a planning evidence strength on four levels. Moderate required five or more contributing studies, at least two rated high on the MMAT, and a direction consistent across settings and sensitivity analyses; low followed when one condition failed or the direction was mixed, very low when most were rated low on the MMAT. High also required a pooled result whose confidence and prediction intervals excluded zero. This is a pragmatic judgement for planning, not a validated certainty-of-evidence framework such as GRADE.",
    },
}

lines = open(KO_MD, encoding="utf-8").read().split("\n")
en = json.load(open(ENP, encoding="utf-8"))
en_by = {u["id"]: u for u in en}
changed = 0
for uid, d in NEW.items():
    k = int(uid[1:]) - 1
    cur = lines[k]
    if cur == d["ko"]:
        continue
    assert cur.startswith(d["old_head"]) or cur[:10] == d["ko"][:10], f"{uid}: 정본의 그 줄이 예상한 문단이 아니다 — {cur[:40]}"
    assert uid in en_by, uid
    assert "—" not in d["en"] and "—" not in d["ko"]
    lines[k] = d["ko"]
    en_by[uid]["en"] = d["en"]
    changed += 1
open(KO_MD, "w", encoding="utf-8", newline="").write("\n".join(lines))
json.dump(en, open(ENP, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
words = sum(len(d["en"].split()) for d in NEW.values())
print(f"[2장 재작성] 바꾼 문단 {changed}개 / {len(NEW)}개 · 새 영문 {words}단어(2.6절 첫 문단은 그대로)")
