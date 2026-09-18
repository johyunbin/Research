# PRISMA 2020(27 + 12) · PRISMA-S(16) 항목 소재 대조표 — Manuscript_KO.md (커밋 ed5e4d6 기준)

작성 2026-09-18 · 대상 `01_논문작업/Manuscript_KO.md` · 쪽·행 번호는 영문 확정 후 부여(여기서는 절 번호로만 지목).
인용은 원고 원문 발췌(15자 내외). 판정 = **충족 / 부분 / 없음**.
대조에 함께 쓴 자료: `_claude/figures/fig_data.json` · `fulltext/prisma_flow.md` · `fulltext/ma/*` ·
`osf_registration_draft_EN_20260802_211715.md` · `review/osf_update_draft_20260918_175452.md` · `fulltext/analysis_rules.md` · `fulltext/deviation_log.md`.

---

## 1. PRISMA 2020 본문 27항목

| 항목 | 요구 | 원고 소재(절·인용) | 판정 | 보완 방향 |
|---|---|---|---|---|
| 1 Title | 체계적 문헌고찰임을 제목에 표시 | 제목 "…a systematic review and meta-analysis of forward and reverse pathways" | 충족 | 다만 "meta-analysis of forward and reverse pathways"는 순·역방향을 **각각** 메타분석했다는 인상을 주므로 문구 조정 권고(실제 순·역 혼재 합성은 상관 클러스터 1개뿐) |
| 2 Abstract | PRISMA-A 12항목 | 초록 전체 | 부분 | 아래 §2 표 참조(적격 기준·자금·등록번호 누락) |
| 3 Rationale | 기존 지식 맥락에서 리뷰의 근거 | 1.2 "체계적 종합은 찾을 수 없었다" · 1.5 전체 | 충족 | — |
| 4 Objectives | 명시적 질문·목표 | 1.6 "네 개의 연구 질문을 설정했다"(RQ1–RQ4) | 충족 | RQ와 2.2 적격 기준의 PICO 대응을 1문장으로 연결하면 더 명확 |
| 5 Eligibility criteria | 적격 기준과 종합을 위한 그룹화 | 2.2 "다음 기준을 모두 충족한 연구를" · 2.5 다섯 도메인 · 2.7 클러스터 요건 | 부분 | ①"관찰 가능한 행태"에 자기보고 포함을 2.2에 명시했으나, **지각 평정을 결과로 쓴 효과(Mansouri 2025 보행 쾌적성)가 합성에 들어간 점**과 충돌 → 2.2에 예외 규칙 명시 또는 해당 효과 제외 ②등록본의 "clinical populations 제외"·"pure simulations 제외"가 2.2에 없음 |
| 6 Information sources | 출처별 검색 실행(최종)일 | 2.3 "2026년 8월 2일에 Web of Science" · 2.3 인용 추적·OpenAlex 기술 | 부분 | 투고 전 **검색 갱신 여부** 진술 없음(9월 작업은 전문 재확보였고 검색은 8월 2일 그대로임을 명시) · OpenAlex 검색 실행일이 2.9에만 있음 → 2.3으로 이동 |
| 7 Search strategy | 모든 DB의 전체 검색식과 제한 | Appendix A 전체 · 2.3 "데이터베이스별 검색식은 Appendix A" | 충족 | — |
| 8 Selection process | 선별 인원·독립성·자동화 도구 상세 | 2.4 "AI 보조 결과를 한 명의 리뷰어가" | 부분 | **자동화 도구의 이름·모델·버전·실행일·프롬프트가 전무**. PRISMA 8이 요구하는 "details of automation tools used" 미충족 → 2.4에 도구 명세 + 부록에 프롬프트 |
| 9 Data collection process | 추출 인원·독립성·자동화 도구 | 2.5 "표준화된 추출 양식을 사용해" · 2.4 마지막 문장 | 부분 | 항목 8과 동일. 추출도 AI 보조임이 2.4에만 간접 기술 → 2.5에 명시 |
| 10a Data items (outcomes) | 결과 정의, 결과별 어떤 값을 구했는지 | 2.5 "행태 결과는 이동, 체류, 공간이용" · 2.7 우선순위 규칙 | 충족 | — |
| 10b Data items (other) | 그 밖의 변수 | 2.5 "서지 정보, 국가, 세팅, 연구 설계" | 충족 | — |
| 11 Study risk of bias | 도구·평가 인원·독립성·자동화 | 2.6 "MMAT 2018로 평가했다" | 부분 | **평가자 수·독립성 진술 없음**(실제 1인 + AI 보조). 절단 재평가 13편/등급 이동 5편 수치도 없음 |
| 12 Effect measures | 효과 지표 | 2.7 "Hedges' *g*로 산출했고" · Chinn 변환 · Fisher's *z* | 충족 | Chinn 변환값에 소표본 보정 J를 적용하지 않았으므로 표제 "Hedges' *g*"에 각주 권고 |
| 13a Synthesis: eligibility | 어떤 연구를 어떤 합성에 넣었는지 | 2.7 "같은 대비 방식으로 다룬 독립 효과가 3개" | 부분 | **사전 규약(`analysis_rules.md` §2)의 대비 프레임 분리(N/P) 원칙이 실행되지 않았고 원고에 언급도 없음** → 클러스터 구성 규칙을 실제대로 재기술 + 2.9에 편차 기록 |
| 13b Data preparation | 결측 처리·변환 | 2.7 "상관계수는 Fisher's *z*로 변환해" | 부분 | **결측값 복원(군당 n 균등 가정·검정통계량에서 SD 역산·보고 CI에서 분산 역산)이 원고 어디에도 없음**에도 Table 3에 "Excluding imputed input" 행만 존재. OSF 갱신 문안 §12에는 3종 모두 기술돼 있어 원고–등록본 불일치 |
| 13c Tabulation / visual | 표·그림 제시 방법 | Fig. 5·6·7(방향·측정방법·증거지도), Table 1·2 | 충족 | — |
| 13d Synthesis methods | 모형·τ² 추정법·소프트웨어 | 2.7 "REML 랜덤효과 모형으로 합성하고" · Hartung–Knapp · Python 3.13 | 충족 | 예측구간 산출식(자유도 *t*<sub>*k*−2</sub>)과 *I*² 산출 근거(고정효과 *Q* 기반)를 1문장 추가 권고 |
| 13e Heterogeneity exploration | 하위그룹·메타회귀 | 2.7 "하위그룹 분석은 …수행하지 않았다" · 4.2 노출 유형별 평균 | 충족 | 4.2의 "자연음 +0.76, 기계음 +0.75"가 **단순 평균**임을 표기(가중 합성 시 +0.72 / +0.69) |
| 13f Sensitivity analyses | 민감도 분석 | 2.7 "아홉 가지 민감도 분석으로 확인했다" · Table 3 | 부분 | 2.7은 아홉 축을 예고하나 Table 3에는 13종이 있음(사후 추가 5종은 2.7 말미·2.9에 흩어져 있음) → Table 3에 "사전 계획/사후 추가" 열 또는 각주 |
| 14 Reporting bias assessment | 보고 편향 평가 방법 | 2.7 "*k* ≥ 10인 경우에만 수행하기로 했다" | 충족 | trim-and-fill 미수행도 함께 기재하면 OSF 갱신 문안 §18과 완전 정합 |
| 15 Certainty assessment | 근거 확실성 평가 방법 | 2.8 "GRADE와 같은 …체계는 아니다" | 부분 | **형식 확실성 평가(GRADE)를 수행하지 않았음을 명시적으로 진술**하고, 계획 근거 강도의 결합 규칙·임계값·평가자 수를 부록으로 |
| 16a Study selection results | 선별 흐름 수치와 흐름도 | 3.1 "데이터베이스 검색에서 2,073건" · Fig. 1 | 부분 | ①3.1에 Fig. 1의 '기타 방법' 열 집계(757 스크리닝 · 94 확보 대상 · 87 평가)가 없어 대조가 어려움 ②**9월 재확보의 산출(재평가 111편 → 포함 16 · 민감도 5 · 배제 90)이 Results에 전혀 없음** |
| 16b Excluded studies | 전문 평가 후 배제 연구를 **인용하고** 사유 제시 | — | **없음** | 부록(또는 Supplementary) 신설 필수. 원자료는 `fulltext/ft_exclusion_reasons.csv`에 코드별로 이미 존재(전문 배제 86 + 54 + 8 = 148건) |
| 17 Study characteristics | 연구별 특성 | 3.2 "포함 연구의 특성은 Table 1에" · Appendix B Table B1 | 충족 | — |
| 18 Risk of bias in studies | **연구별** 편향 위험 판정 제시 | 3.3 "MMAT 등급은 high 25편(22%)" · Appendix B MMAT 열 · Fig. 3 | 부분 | Appendix B는 **총괄 등급만**, Fig. 3b는 **문항별 집계만** → 연구 × MMAT 문항 판정표(Yes/No/Can't tell) 부록 필요 |
| 19 Results of individual studies | 각 연구의 요약 통계·효과 추정치 | Table 2(합성 기여 17편) | 부분 | 나머지 96편의 개별 결과(방향·핵심 결과)가 표로 제시되지 않음 → Appendix B에 "key finding / direction of effect" 열 추가(원자료 `corpus_v4_extraction.csv` 존재) |
| 20a Results of syntheses | 각 합성의 기여 연구 특성·편향 위험 요약 | 3.4 "17편의 연구가 합성에 기여했다" · Table 2 MMAT 열 | 충족 | — |
| 20b Summary estimates | 요약 추정치·CI·PI·이질성 | Table 3 "−0.47 [−2.06, +1.11]" · 95% PI 열 · *I*² 열 | 부분 | **2.7이 "τ²와 *I*²로 평가"한다고 했으나 τ²가 결과 어디에도 없음**(원고 전체에서 τ²는 2.7·2.9 두 곳뿐) → Table 3에 τ² 열 추가 |
| 20c Heterogeneity investigations | 이질성 원인 조사 결과 | 4.2 "노출 유형으로 나누면 평균이 거의 같았고" | 부분 | 20b와 같은 각주 처리(단순 평균 여부)와, 상관 클러스터의 *I*² 95.7%에 대한 구성요인 분해(방향·지표 종류) 제시 권고 |
| 20d Sensitivity results | 민감도 분석 결과 | 3.5 "민감도 분석 결과는 Table 3에" · Table 3 | 충족 | — |
| 21 Reporting biases | 보고 편향 평가 결과 | 3.5 "출판편향은 평가하지 않았다" | 충족 | — |
| 22 Certainty of evidence | 결과별 근거 확실성 | 4.4 "계획 근거 강도가 high에 도달한" · Table 4 | 부분 | 항목 15와 동일. Table 4 주에 "검증된 확실성 체계가 아니다"는 있으나, **형식 확실성 평가 미수행 사실 자체**를 Methods·Results에 한 번 더 명시 |
| 23a Interpretation | 다른 근거와 대조한 해석 | 4.1 "선행 종합과 이어지되 다른 층위를" | 충족 | — |
| 23b Limitations of evidence | 포함된 근거의 한계 | 4.6 "증거 기반이 지리적으로 편중돼" | 부분 | 보행속도 클러스터의 품질 민감도 불가(*k* = 0), 상관 클러스터에 MMAT high 0편이라는 사실이 4.6에 없음 |
| 23c Limitations of review processes | 리뷰 수행의 한계 | 4.6 "한 명의 리뷰어가 AI 보조 결과를" | 충족 | — |
| 23d Implications | 실무·정책·연구 함의 | 4.4 Table 4 · 4.7 "여섯 가지 연구 우선순위를 시사한다" | 충족 | — |
| 24a Registration | 등록 정보와 등록번호 | 2.1 "OSF Registries에 사전등록했으며(osf.io/7ew8q)" | 충족 | — |
| 24b Protocol access | 프로토콜 열람 방법(없으면 없다고) | 2.1 · Data availability "OSF 프로젝트(osf.io/7ew8q)에 공개" | 충족 | 등록 레코드와 프로젝트 구성요소의 구분(둘 다 같은 ID로 표기됨)을 1줄 명확화 권고 |
| 24c Amendments | 등록 대비 변경사항 | 2.9 "프로토콜과 달라진 사항은 다음과" | 부분 | 미기재 편차: **대비 프레임(N/P) 미이행 · *k* < 5 "탐색적" 라벨 미적용 · SWiM 지침 미이행 · 효과 방향 투표계수 미산출 · 파일럿 10편 미실시 · Rayyan/ASReview 미사용 · 결측 복원 절차 · OpenAlex 누락이 자체 감사로 발견됐다는 사실 · 인용추적 갈래의 의도 아웃컴 지시 불일치(D5-2) · MMAT 범주 사전배정 폐기(D2-1)** |
| 25 Support | 재정 지원 | Declarations "This research received no specific grant" | 충족 | — |
| 26 Competing interests | 이해상충 | Declarations "The author declares no competing" | 부분 | 저자 본인 연구 1편이 포함된 사실(4.6)이 이해상충 진술과 연결돼 있지 않음 → 선언부에 1줄 교차 언급 |
| 27 Availability of data/code | 자료·코드·자료 공개 | Data availability "추출 자료, 품질평가 결과, 메타분석" | 충족 | 공개 파일 목록에 추출 양식·MMAT 문항 판정표·배제 목록을 포함하도록 문구 확장 |

**본문 27항목 집계** — 충족 15 · 부분 11 · **없음 1(16b)**
부분/없음 항목 번호: **2, 5, 6, 8, 9, 11, 13a, 13b, 13f, 15, 16a, 16b(없음), 18, 19, 20b, 20c, 23b, 24c, 26**
(13a·13b·13f는 하나의 항목군 13의 하위이므로 상위 집계에서는 "13 부분"으로 1항목으로 세어도 무방)

---

## 2. PRISMA 2020 초록 12항목(PRISMA-A)

| 항목 | 요구 | 초록 소재(인용) | 판정 | 보완 방향 |
|---|---|---|---|---|
| A1 Title | 체계적 문헌고찰임을 표시 | 제목 "systematic review and meta-analysis" | 충족 | — |
| A2 Objectives | 목적 또는 질문 진술 | "본 연구는 OSF에 사전등록한 프로토콜에 따라" 앞 문장 "…종합된 적이 없다" | 부분 | "목적은 …을 종합하는 것이다" 형태의 명시적 목적 문장 1개 추가 |
| A3 Eligibility criteria | 적격 기준 | — | **없음** | "도시 옥외공간의 관찰 가능한 행태를 측정한 영어 동료심사 실증 연구" 수준의 1절 삽입 |
| A4 Information sources | 출처와 최종 검색일 | "Web of Science, Scopus, PubMed 검색(2026년 8월)에 인용 추적과 보조 색인" | 충족 | — |
| A5 Risk of bias | 편향 위험 평가 방법 | "MMAT 2018(Mixed Methods Appraisal Tool)로 평가했고" | 충족 | — |
| A6 Synthesis of results | 결과 제시·합성 방법 | "Hartung–Knapp 보정을 적용한 REML 랜덤효과 모형으로 합성했다" | 충족 | — |
| A7 Included studies | 포함 연구 수와 참가자 수 | "113편의 적격 연구를 확인했다" | 부분 | 참가자 총수 또는 "참가자 수를 보고한 64편" 정도의 규모 지표 1구 추가 |
| A8 Synthesis results | 주요 결과의 효과추정치·구간 | "*k* = 4, *g* = +0.68, 95% CI [+0.20, +1.16]" 등 | 부분 | 신뢰구간이 0을 포함한 두 클러스터(보행속도·체류)도 추정치를 병기해야 선택적 보고로 읽히지 않음 |
| A9 Limitations of evidence | 근거의 한계 | "네 클러스터 모두 95% 예측구간이 0을 포함해" | 충족 | — |
| A10 Interpretation | 결과의 일반적 해석 | "모니터링으로 검증할 근거 기반 설계 가설을 지지한다" | 충족 | — |
| A11 Funding | 주요 재정 지원 | — | **없음** | "본 연구는 외부 지원을 받지 않았다" 1구 추가 |
| A12 Registration | 등록명과 등록번호 | "OSF에 사전등록한 프로토콜에 따라" | 부분 | **등록번호(osf.io/7ew8q)가 초록 본문에 없음** — 현재는 원고 머리말 메타데이터에만 존재 → 초록 말미에 삽입 |

**초록 12항목 집계** — 충족 6 · 부분 4 · 없음 2
부분/없음 항목: **A2, A3(없음), A7, A8, A11(없음), A12**

---

## 3. PRISMA-S(검색 보고 16항목)

| 항목 | 요구 | 원고 소재(절·인용) | 판정 | 보완 방향 |
|---|---|---|---|---|
| S1 Database name | 각 DB의 이름과 플랫폼 | 2.3 "Web of Science Core Collection, Scopus, PubMed" | 부분 | **플랫폼·벤더(예: Web of Science via Clarivate, Scopus via Elsevier)와 수록 기간이 없음** |
| S2 Multi-database searching | DB마다 검색식을 따로 보고 | Appendix A(WoS · Scopus · PubMed · OpenAlex 4종 전문) | 충족 | — |
| S3 Study registries | 임상·연구 등록부 검색 여부 | — | **없음** | "연구 등록부는 검색하지 않았다" 1구 명시(해당 없음이어도 진술이 요구됨) |
| S4 Online resources and browsing | 웹사이트·브라우징 검색 | 2.3 OpenAlex 보조 검색 기술 | 부분 | OpenAlex를 "보조 색인 검색"으로 기술했으나, 그 밖의 웹 자원·브라우징을 하지 않았다는 진술이 없음 |
| S5 Citation searching | 후방·전방 인용 추적의 대상·도구·절차 | 2.3 "84편의 참고문헌과 피인용 문헌을 OpenAlex에서" · 2.9 "한 차례만 수행했다" | 충족 | 인용 추적 실행일(2026-08-03)을 2.3에 병기하면 완전 |
| S6 Contacts | 저자·전문가 연락 | 2.9 "저자 연락은 수행하지 않았다" | 충족 | — |
| S7 Other methods | 그 밖의 식별 방법 | 2.3 "두 가지 방법을 추가로 사용했다" | 충족 | — |
| S8 Full search strategies | 모든 출처의 전체 검색 전략 | Appendix A 전문 | 충족 | — |
| S9 Limits and restrictions | 적용한 제한과 그 정당화 | 2.3 "출판 기간은 제한하지 않았으며 영어 학술지 논문으로 한정" | 충족 | 영어 제한의 근거·영향은 4.6에 있음 ✔ |
| S10 Search filters | 사용한 필터(검증된 필터 포함) | — | **없음** | "검증된 검색 필터(예: 연구설계 필터)는 사용하지 않았고, 제한은 검색식에 직접 포함했다" 1구 |
| S11 Prior work | 기존 검색 전략의 차용·수정 여부 | 2.3 "적격성이 이미 확인된 논문 5편이 모두 검색되는지 확인해 점검했다" | 부분 | 벤치마크 5편의 **서지 정보**가 없고, 기존 published 검색 전략을 차용했는지 여부 진술이 없음 → 부록에 5편 목록 |
| S12 Updates | 검색 갱신 여부·날짜 | — | **없음** | **투고 전 검색을 갱신하지 않았음**을 명시 필요. 9월 작업은 "이미 식별된 레코드의 전문 재확보"였고 새 검색이 아니라는 점이 2.4에서도 구분되지 않음. 2026년 게재 연구가 다수 포함돼 있어 심사에서 반드시 물어봄 |
| S13 Dates of searches | 각 검색의 실행일 | 2.3 "2026년 8월 2일에" | 충족 | OpenAlex 실행일(8월 2일)·스크리닝일(8월 6일)이 2.9에만 있음 → 2.3으로 이동 권고 |
| S14 Peer review | 검색 전략의 동료검토(PRESS 등) | — | **없음** | "검색 전략은 사서 동료검토를 받지 않았으며, 대신 기지의 적격 논문 5편에 대한 회수 검사를 수행했다"로 진술 |
| S15 Total records | 출처별 회수 건수 | 3.1 "Web of Science 1,010건, Scopus 850건, PubMed 213건" | 부분 | **OpenAlex의 원 회수 건수가 없음**(원고는 고유 352건·스크리닝 329건만 제시; 등록본에는 873건으로 기재) · 인용 추적의 backward 413 / forward 1,660 분해도 Fig. 1·본문에 없음 |
| S16 Deduplication | 중복 제거 절차·사용 도구 | 3.1 "중복 757건을 제거한" (결과 수치만) | **없음** | **제거 방법·도구·매칭 기준(DOI/제목 정규화 등)이 전무** → 2.3 또는 2.4에 1–2문장 |

**PRISMA-S 16항목 집계** — 충족 8 · 부분 4 · **없음 4**
부분/없음 항목: **S1, S3(없음), S4, S10(없음), S11, S12(없음), S14(없음), S15**, S16(없음)
※ 엄밀 집계: 없음 = S3 · S10 · S12 · S14 · S16(5항) · 부분 = S1 · S4 · S11 · S15(4항) · 충족 = S2 · S5 · S6 · S7 · S8 · S9 · S13(7항)

---

## 4. 한눈에 — 보완 우선순위

| 순위 | 항목 | 작업 |
|---|---|---|
| 1 | 16b · 18 · 19 | 부록 3종 신설: 전문 배제 목록(인용 + 사유 코드) · 연구 × MMAT 문항 판정표 · Appendix B에 연구별 핵심 결과·방향 열 |
| 2 | 24c · 13a · 13b | 2.9 확장: 대비 프레임(N/P) 미이행 · "탐색적" 라벨 미적용 · SWiM 미이행 · 결측 복원 3종 · OpenAlex 누락 경위 |
| 3 | S12 · S16 · S14 · S10 · S3 | 2.3에 4–5문장 추가(갱신 없음 · 중복 제거 방법 · 동료검토 없음 · 필터 없음 · 등록부 미검색) |
| 4 | 8 · 9 · 11 | AI 보조 도구 명세(모델·버전·실행일)와 프롬프트 부록 + 품질평가 평가자 수·독립성 |
| 5 | 20b · 20c | Table 3에 τ² 열, 4.2의 하위 평균 산출 방식 표기 |
| 6 | 2(A3·A11·A12) · 15 · 22 · 26 | 초록에 적격 기준 1절·자금·등록번호, 확실성 평가 미수행 명시, 선언부에 자기 인용 교차 언급 |
