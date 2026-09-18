# 최종 검토 3단계 — 결정 요청 초안 (2026-09-18, 검토 회신 통합 전 선작성)

각 항목: 배경(출처) · 선택지 · 권장 · 초안. 사용자 결정 후 4단계에서 승인분만 반영한다.

## D-A 제목 (CA-04 · B1)
- 현재: *Soundscape and human behaviour in urban open space: a systematic review and meta-analysis of forward and reverse pathways*
- 문제: 메타분석은 4클러스터·17편(전체의 15%)이고 k < 5 가 셋, 역방향은 빈도 집계뿐 → "meta-analysis of … pathways"가 실제보다 크게 읽힘.
- 대안: (1) *Soundscape and human behaviour in urban open spaces: a systematic review of forward and reverse evidence with exploratory meta-analyses* **(권장)** (2) *Acoustic environments and observable behaviour in urban open spaces: a systematic review and meta-analysis of bidirectional evidence* (3) 현행 유지 + 초록에서 범위 한정.

## D-B 초록 PRISMA-A 보완 (CA-18)
- 누락: 목적 문장 · 적격 기준 요약 · 등록번호 · 자금. 250단어 한도는 번역 후 조정.
- 초안(삽입 위치 = 둘째 문장 앞): "본 리뷰의 목적은 도시·경관 공공공간에서 음환경과 관찰 가능한 행태의 관계를 두 방향 모두에서 종합하고, 그로부터 도출되는 계획 조치의 근거 강도를 판정하는 것이다. 음환경을 노출 또는 결과로 다루고 이동·체류·공간이용·활동·사회적 상호작용 가운데 하나 이상을 측정한 영어 동료심사 학술지 논문을 적격으로 했다(OSF 사전등록 osf.io/7ew8q, 별도 자금 없음)."

## D-C 포함 연구 113편의 서지 (D11 · LUP §2.3 "APA 6th §6.26")
- 현황: 참고문헌 55건 중 포함 연구 약 33편, 나머지 약 80편은 부록 B 라벨만.
- 선택지: (1) **본문 참고문헌에 전부 편입 + 포함 문헌 표시(*)** — 규정 문자 그대로, +80건(영문 약 2,000단어; Deng et al. 2025 는 186건으로 게재) **(권장)** (2) 보충자료 S1 "References of included studies" — 규정 위반 소지 (3) 부록 B에 DOI 열 추가 — 규정 부분 충족.
- 자료: `fulltext/appendix_b_crossref_all.json` → Vancouver 생성은 `build_numbered_refs.py` 함수 재사용, 번호 인용은 `insert_citations.py` 재번호.

## D-D 소리–행태 상관 클러스터 (CA-01 · M1)
- 선택지: (1) **유지 + 3.4·2.7 에 "합성값은 연관의 크기이며 공통 유의성(valence)이 없다·탐색적" 한 문장 명시(수치 불변) (권장)** (2) 유의성별 재코딩(수치 변경·재등록 편차 추가).

## D-E 자료 저장소 (D7 · CA-16)
- 선택지: (1) **OSF 프로젝트(osf.io/kpy2t, 등록본과 연결, DOI 발급) (권장)** (2) Zenodo (3) Mendeley Data(Elsevier 연동).
- 4단계: 선택 저장소에 `extraction·quality·ma 입력·코드·deviation_log(구버전 수치 "9월 갱신으로 대체" 표기)` 패키지 생성, Data availability 문장에 DOI.

## D-F 생성형 AI 선언 (D8 · CA-08)
- 규정: 원고 준비 과정의 AI 사용은 투고 시 선언 필수(참고문헌 앞 별도 절). 방법 절의 AI 보조 선별과는 별개.
- 선택지: (1) **전면 선언 — 선별·추출 보조(2.4), 코드 검토, 초안 작성·언어 교정·번역 보조에 Claude(Anthropic)를 사용했고 저자가 전 내용을 검토·책임 (권장)** (2) 언어 교정만 선언(2.4와 불일치 위험).
- 2.4 도구 명시(CA-08): "AI 보조 사전분류는 대형 언어 모델(Claude, Anthropic)을 이용했으며 프롬프트·판정 규칙·판정 기록은 OSF에 공개한다" 한 문장 추가 여부(AI 언급 +1).

## D-G 하이라이트 국문 초안 (영문 85자 이내는 번역 후)
1. 도시 옥외공간의 소리와 관찰 가능한 행태를 순방향·역방향 모두 포함해 113편 종합
2. 사회적 상호작용만 정온·자연음 조건에서 유의(g = +0.68); 네 예측구간은 모두 0 포함
3. 소음이 보행을 빠르게 한다는 근거는 MMAT low·헤드폰 연구에 의존
4. 연구–도메인 조합의 42%가 활동→음환경 역방향; 측정 방법의 세대는 누적
5. 계획 레버 10개 중 high 없음; 기계·유지관리 소음 통제가 비교적 근거를 갖춤

## D-H 키워드 (CC-14)
- 현재: soundscape; behaviour; urban open space; systematic review; meta-analysis; landscape planning
- 안: soundscape; observable behaviour; urban open space; social interaction; evidence-informed design; landscape planning (제목과 겹치는 systematic review·meta-analysis 제거).

## D-I 이중 익명 처리 (CC-17 · 2c 익명화 점검)
- 노출 지점: 저자 블록·교신 정보(L9–23) · CRediT(L419) · 4.6 "저자 본인의 연구 1편"(L391) · 부록 B "Jo & Jeon (2020)" · OSF 링크(등록본에 저자명).
- 안: 익명 원고 = 저자 블록·CRediT·사사 제거(표지 파일로) · 4.6 은 "리뷰 저자의 연구 1편"으로 유지(포함 연구 라벨은 가리지 않음 — 가리면 코퍼스 왜곡) · OSF 링크는 유지(PRISMA 항목 24a 필수; 편집자 재량). 빌더에 `--anonymous` 옵션.

## D-J Fig. 7 음원 범주 (CA-15 · #12)
- 사실: 2.5 정의 7범주(기타 포함) ↔ `fig_data.json` 6열. 자료 `evidence_counts_v2.csv` 의 "기타·미상" = 31 레코드(교통 136·자연음 110·음악 84·인간 68·일반 소음 16·항공기 4).
- 안: **`fig_data.py` SOURCES 에 "Other / unspecified" 열 추가 → Fig. 7 재생성·캡션 갱신 (권장)** / 대안: 2.5·3.8 에 "기타 범주는 그림에서 제외" 명시.

## D-K 계획 근거 강도 판정 규칙 (CA-05 · Q-03)
- 현황(2.8): 고려 요소만 나열, 결합 규칙 없음. 레버 자료(`design_matrix_v2.csv`)를 역산하면 암묵 규칙은 다음과 같고 L7 만 벗어난다.
  - very low: 기여 연구의 대부분이 MMAT low 이거나 합성 결과가 헤드폰·저품질 증거에 의존(L9)
  - low: 기여 연구 5편 미만이거나 high 2편 미만이거나 방향이 혼재·맥락 의존(L5·L6·L8·L10)
  - moderate: 기여 연구 5편 이상 + high 2편 이상 + 세팅을 가로질러 방향 일관(L1·L2·L3·L4)
  - high: moderate 조건 + 합성 신뢰구간·예측구간이 0 배제 + 민감도 유지 — 해당 없음
  - **L7**(10편·high 2·"promotes")은 규칙상 moderate 이나 low 로 판정됨 — Table 4 주석대로 방문객 수 근거가 부족해 사실상 "mixed"임.
- 선택지: (1) **2.8 에 위 규칙을 명문화 + L7 방향을 mixed 로 정정(등급 low 유지) (권장)** (2) 현행 유지 + 4.6 한계만 (3) GRADE 영역 기반 판정표 도입(재판정 필요).

## D-L RQ4 결과 절 (CA-13)
- 현황: Table 4 가 논의(4.4)에서 처음 등장 → RQ4 의 "답"이 결과 절에 없음.
- 선택지: (1) **3.9 "Planning levers" 신설 — Table 4 + 등급 분포 문단을 결과로 이동, 4.4 는 해석·함의만 (권장)** (2) 현행 유지(LUP 예시 Huang 2026 처럼 함의는 논의).

## D-M "방향성 레코드" 용어 (CA-12 · CC-07)
- 문제: PRISMA 의 서지 "레코드"와 연구×도메인 단위 "레코드"가 같은 낱말 → 208건 vs 113편 혼동.
- 안: **"연구–도메인 조합(study–domain pair)"으로 개명(초록·3.6·4.1·5장·Fig. 5 캡션) + 연구 단위 역방향 비율(39/113)을 3.6 에 병기 (권장)**.

## D-N 이미 결정된 항목(확인만)
- Q-01 클러스터 방침 (b) 유지+공개 ✔ · Q-02 SWiM·고정효과·인접 리뷰 참고문헌 = 편차 보고 ✔(잔존 위험 CA-06: 비합성 96편의 결과 방향 미종합 — 심사 지적 가능성 B) · Q-04 논의 재배치 ✔ 수행 · Q-06 10% 재스크리닝 미수행·편차 보고 ✔ · Q-07 Table 1 단일 범주 ✔ 반영 · Q-11 분량 = 번역 후.

## D-O 기계적 정정(승인만 받으면 4단계에서 일괄 적용)
- CA-17 2.2 넷째 기준: "…중 하나 이상을 결과로 측정한 연구로 한정했으며" → "…중 하나 이상을 결과로, 역방향 연구에서는 노출로 다룬 연구로 한정했으며".
- CA-07 2.9 에 한 문장: "등록한 RQ3 의 하위 질문(측정 방법에 따라 결론이 달라지는가)은 클러스터당 효과 수가 적어 검정하지 못했고 4.5절에서 이질성의 원천으로만 논의했다."
- CA-03 2.7 에 "*k* 가 5 미만인 클러스터의 합성은 탐색적(exploratory)으로 해석했다" · 2.9 에 "분석 규칙의 부정/긍정 대비 분리 원칙은 클러스터당 효과 수가 적어 적용하지 못했고 혼성 대비를 함께 합성했다".
- CB-02 사후 하위그룹(자연음 +0.76/기계 소음 +0.75): 2.7 "하위그룹 미수행"과 충돌 → 4.2 문장을 "노출 유형별로 나눠 본 사후 기술(subgroup 분석 아님)"로 명시하거나 삭제.
- CB-06 Fig. 1 캡션에 "두 경로의 2,073건은 우연의 일치" 주석 · CB-07 Cao & Kang 반올림 규칙(수치 검증 결과 반영) · CB-26 deviation_log 구버전 표기 · CB-27 `ma_forest_data.json` 라벨 "Bao 2026"→"Fu 2026".
- 문체 2c 스크립트(`style_pass_20260918.py`, 21건) — 검토 에이전트 종료 후 적용.

## D-P 보충자료·부록·그림 구성 (CA-10·CA-11·1d)
- 안: 부록 A(검색식)·B(연구 특성)는 본문 부록 유지 / 보충자료 S1 효과 변환·복원 경로표(`ma_update_effects.csv`·입력표 note) · S2 배제 연구 목록·사유(`ft_exclusion_reasons.csv`) · S3 연구별 MMAT 문항 판정표(`quality_v2.csv`) · S4 PRISMA 2020·PRISMA-S 체크리스트(영문 확정 후 쪽 기재).
- 그림: 8종 → Fig. 5(방향)+Fig. 6(측정 방법) 2패널 통합, Fig. 2(지리·시기)는 보충 이동 검토 → 본문 6–7종. 사용자 재작도 Fig. 1·8 은 pptx → PDF(벡터)로 제출.

## D-Q APA 변환 시점 (D10)
- 권장: 번역 후 서식 단계에서 스크립트 변환(번호 인용이 한글본 대조에 유리, 단어 수 영향).
