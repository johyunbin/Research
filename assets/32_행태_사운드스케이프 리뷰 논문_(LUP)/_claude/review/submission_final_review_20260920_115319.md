# paper32 투고 직전 최종 검토 보고 (2026-09-20)

대상: `01_논문작업/260921_LUP_투고/` 의 제출 파일 전부. 기준 커밋 `3f4721c`.
검토자: 독립 검토 5(R1 논리 · R2 설명 불일치 · R3 AI 투와 영문 · R4 제목·하이라이트·초록·키워드·커버레터 · R5 읽는 사람 눈) + ChatGPT(논리·영문) + Gemini(불일치) + 본체의 기계 대조.
원칙: 새 통계 분석은 하지 않는다. 사실·수치·논리 단절은 고치고(A), 뜻이 바뀌지 않는 문장 손질은 고치고(B), 제목·하이라이트·초록 문장·주장의 세기가 달라지는 것은 고치지 않고 아래 **결정 목록**으로 올렸다.
외부 모델 참고: ChatGPT·Gemini 는 요청한 사고 수준이 적용되지 않은 강등 산출물이었다(브로커 기록). 두 결과는 참고로만 썼고, 채택한 지적은 모두 원문과 데이터로 다시 확인했다.

## 1. 고친 것

### 1.1 사실·수치·논리 (A)

| # | 위치 | 문제 | 고친 내용 | 근거 |
|---|---|---|---|---|
| 1 | 3.3절 끝 문장 | 순방향 155 + 역방향 111 = 266 인데 3.5절은 248쌍. 기존 설명("양방향 연구는 각 방향에 하나씩", "메타분석 밖 연구 포함")으로는 차이가 설명되지 않음(그 규칙이면 160·128 이어야 함). R1·R2·R5·Gemini 공통 지적 | 실제 계수 규칙으로 교체: 양방향 연구의 조합 40건은 결과가 보고된 방향마다 한 번씩 세었다(순방향 35, 역방향 23) → 두 집계의 합이 248보다 많다 | `direction_coding_merged.csv` 재집계: 248쌍·113편, 두 방향 모두인 쌍 18, 120+35=155, 88+23=111 |
| 2 | 3.5절 | "208쌍 중 24쌍(12%)만 음향 결과, 나머지는 평가" — 음향/평가 구분은 역방향 88쌍에만 있는데 분모가 208이라 순방향 120쌍까지 '평가'가 됨. R1·R2·R5·ChatGPT 공통 | "역방향 88쌍 중 24쌍만 음향 결과, 나머지 64쌍은 평가만; 역방향을 음향 결과로 좁히면 208쌍의 12%" | `update_manuscript_direction_20260918.py` 의 산출: 88 = 음향 12 + 둘 다 12 + 평가만 64, 24/208 = 12% |
| 3 | 서론(선행 리뷰) | Wang 등(2026)이 "이동을 다루지 않았다"고 했으나 4.1절은 같은 리뷰의 보행·자전거 결론을 인용 | "보행과 자전거 이용은 다뤘으나 체류, 공간이용, 사회적 상호작용은 다루지 않았다" | 4.1절 본문, 서지 제목(physical activity) |
| 4 | 4.5절·5장 | "보행속도 연구는 모두 low" — low 인 것은 합성된 세 편. 4.1절은 high 등급 보행 연구 두 편을 명시 | "합성에 들어간 보행속도 연구", "합성 추정치는 … 세 편에 근거" | Table 2·Table 4(L9: 1/0/4)·4.1절 |
| 5 | 3.4절 끝·5장 | 예측구간이 0을 포함한다는 것을 "새 연구가 무엇을 얻을지 예측 못 한다 / 같은 값이 재현되지 않는다"로 해석 — 과함 | "새로운 세팅에서 효과의 방향조차 예측해 주지 않는다"로 정밀화 | 예측구간의 정의 |
| 6 | 3.4절 첫 문단 | 2.6절의 "효과 다섯 개 미만은 탐색적" 기준이 k=3·3·4 클러스터에는 적용되지 않고 k=7 클러스터에만 exploratory 표기 | 한 문장 추가: 조건을 대비한 세 클러스터는 효과가 각각 다섯 개 미만이어서 탐색적으로 읽는다(2.6절). "조건 대비 클러스터"의 뜻도 여기서 드러남 | 2.6절·Table 3 |
| 7 | 4.6절 | "공항 주변 옥외공간에서 행태를 측정한 두 편" — 3.6절이 지목한 Guo 등(2022)은 도시 삼림공원 연구 | "옥외공간의 행태를 항공기 소음과 관련지은 것은 두 편" | 추출표(`table1_v2.csv`) |
| 8 | 5장 | 세 번째 물음(센싱이 기존 방법을 대체했는가)의 답이 결론에 없음 | 한 문장 추가(3.6절 결과의 재진술) | 3.6절 |
| 9 | Table 1 주석 | 표에 없는 이름 "field or natural experiment" | "field or quasi-experiment" | Table 1 행 이름 |
| 10 | Table 3 주석 | "(Sections 2.6 and 2.1)" — 민감도 전용 연구의 규정은 2.2절 | "(Sections 2.2 and 2.6)" | 2.2절 |
| 11 | AI 선언(표지·선언부) | "literature screening" 만 언급 ↔ 2.4절은 "Screening and data extraction" | "literature screening and data extraction" (세 단어 추가, 그 밖의 부연 없음) | 2.4절 |
| 12 | CRediT | "Writing, original draft, Writing, review & editing" | 공식 용어 "Writing – original draft, Writing – review & editing" | CRediT 용어 |
| 13 | 원고 속 Fig. 1·Fig. 6 | 폴더의 그림(오늘 05:38 저장본)과 원고에 들어간 그림이 달랐음 | 사용자의 최신 그림을 원고용 그림으로 교체, 재빌드 | 화소 비교(차이 0.0%) |
| 14 | 초록 문단 서식 | 사용자가 ver13 에서 줄 간격 고정값을 지움 | 서식본 ver4 로 반영 | `update_template_20260920_ver4.py` |
| 15 | 쪽 구성 | 글 길이가 바뀌며 "2. Methods" 제목이 쪽 끝에 홀로 남음 | 정리 스크립트가 상위 제목을 함께 다음 쪽으로 넘기도록 수정 | Word 실측 |

### 1.2 읽히지 않던 문장·AI 투 (A/B, 뜻은 그대로)

영문만 고친 것 35건, 한·영을 함께 고친 것 9건. 전체 목록과 사유는 `rewrite/final_review_edits_20260920.json`(60건, 검토자 표기 포함).

- 쉼표로만 이은 절·동사 누락·절대 분사구문: 2.3("combined with AND three concept blocks"), 2.4, 2.5, 2.6(세 곳), 3.2 첫 문단, 3.3(76%·84%의 분모가 드러나도록 "of which"), 4.5(두 곳).
- 선행사·지시가 불명확한 곳: "that exclusion", "its label", "their behavioural counterpart", "the two", "it was 89%".
- 비교 대상 불일치·어색한 어순: "far from conditions", "where whether", "at a far larger scale", "on a United Kingdom campus".
- 처음 나오는 용어의 풀이(최소한): Hedges' g(표준화 평균차), REML(제한최대우도), 예측구간(새 세팅에서 효과가 놓일 것으로 기대되는 범위), k, LAeq(equivalent sound level). 2.1절의 planning lever 에 "(Section 2.7)".
- 2.7절: 네 수준을 moderate → high → low → very low 순으로 다시 적음(기준은 그대로). "A high noise level is a condition; … is a lever." 의 세미콜론 대구를 "whereas"로.
- 서론의 네 물음을 두 문장으로 나눔.
- 3.1절: 84편에 "at that point", 두 번 나오는 2,073에 "the same number by coincidence", 보조 검색의 이름을 Fig. 1 과 같은 "OpenAlex"로 통일.
- 4.3절: "20 of 40 to 5" → "from 20 to 5 of the 40 passers-by in each condition".
- AI 투: 관용구식 짧은 문단 첫 문장 세 곳("Staying lies between the two." "The review's conduct cuts both ways." "The synthesis carries the strongest cautions.")을 풀어 씀. 4.1절 둘째 문단 끝의 되풀이 문장 삭제(같은 문단 가운데 문장과 같은 말). "says nothing about" 세 번 중 하나 교체.

분량: 영문 전체 11,848 → 12,026단어(풀이와 설명문으로 +178). 줄이는 안은 결정 목록 8번.

## 2. 결정 목록 (답을 주시면 바로 반영, 10분 안팎)

### D1. 제목
현재: *Soundscape and human behaviour in urban open space: a systematic review with meta-analysis and a bidirectional evidence map*

- 지적(R4): ① 적격 기준이 지각·선호만 다룬 연구를 빼고 "관찰 가능한 행태"만 받는데 제목은 "human behaviour" 라 범위가 넓게 읽힌다. ② "evidence map" 은 본문에서 2.5절 한 구절과 Fig. 5b 캡션에만 나오고, Fig. 6 의 이름은 "reciprocal evidence framework" 다. "bidirectional" 은 서론이 스스로 부인한 인과 순환을 떠올리게 한다. ③ 예시 LUP 리뷰 4편은 부제의 방법 표지가 하나다.
- **권고 1안**: *Soundscape and observable behaviour in urban open space: a systematic review and meta-analysis of evidence in both directions* (18단어)
- 최소안: "human" → "observable" 만 바꿈.
- 유지안: 그대로. (바꾸면 표지·보충자료 머리·커버레터의 제목도 함께 바꾼다. OSF 등록 제목과 달라지는 것은 통상 있는 일)

### D2. 하이라이트 (2·4·5번)

| # | 현재 | 제안 | 글자 수 |
|---|---|---|---|
| 2 | Most determinable findings (76%) ran in the expected direction | 76% of forward-direction findings ran as hypothesised (110 of 144) | 66 |
| 4 | 42% of classified evidence ran from activity to acoustic environment or soundscape | 42% of the evidence ran from activity to the acoustic environment or soundscape | 79 |
| 5 | No planning action met the level of a design standard; four had moderate support | No planning action reached design-standard strength; four had moderate support | 78 |
- 2번은 정확성 문제다: 76%는 순방향 144건의 값이고 역방향은 84%다. "determinable" 도 처음 보는 독자에게 뜻이 통하지 않는다. 4번은 관사 누락과 "classified evidence" 의 모호함. 1·3번은 그대로 두기를 권한다.

### D3. 초록 (247 → 249단어)

- ① "Most determinable findings (76%) ran in the expected direction" → "Most forward-direction findings that could be judged (76%) ran as hypothesised" (정확성)
- ② "Walking-speed evidence came entirely from studies rated low …" → "The pooled walking-speed estimate rested entirely on studies of low methodological quality …" (본문 4.1절과 어긋남, 1.1의 4번과 같은 문제)
- ③ "A systematic review with meta-analysis covered" → "A preregistered systematic review with meta-analysis drew on" (바로 앞 문장과 "cover" 반복, 절차 정보 보강)
- ④ 마지막 문장의 세미콜론 대구 → ", and the rest should be …"
- 단어 수를 맞추려고 "noise limits set to protect health" → "health-based noise limits", "derived from it" → "that follow". 전문은 이 문서 끝의 부록 A. 반영하면 `03_Abstract.docx` 는 글자만 교체한다.
- ChatGPT 의 "Sound shapes …" → "Sound is associated with …" 는 권하지 않는다(도입 문장의 일반 진술).

### D4. 결론과 4.3절의 "방어 가능한 조치" (R1·R2·ChatGPT 공통)

- 문제: 결론이 꼽은 세 조치 중 회화 간섭(L10)은 Table 4 에서 **Low**(3편, 그중 두 편은 같은 보행자 자료)이고, **Moderate** 인 자연음(L2)과 정온 경로(L3, 9편·high 5편)는 빠져 있다. Table 4 주석은 Low 를 "검증할 가설"로 정의한다.
- **권고**: 결론의 해당 두 문장을 Table 4 의 등급과 맞춘다.
  > The actions planners can currently defend are narrow. Four had moderate support: controlling mechanical and maintenance noise where social interaction is intended, treating added sound as a support for staying rather than for visitor numbers, providing or enhancing natural sounds, and providing quieter routes for walking and cycling, each to be monitored in use rather than applied as a standard. Considering speech interference when siting spaces meant for conversation rests on three studies and remains a hypothesis to test.
  4.3절의 "Speech-interference considerations are worth applying" → "worth testing".
- 대안: 목록은 두고 "Examples include …" 로 비배타적으로만 바꾼다.

### D5. 서론의 첫 물음에 "방향의 일관성" 추가 (R1)

- 초록의 머리 수치 76%는 방향의 일관성에 대한 답인데 서론의 첫 물음은 크기만 묻는다. 권고: "It asks how consistently the reported findings run in the hypothesised direction, how large the association … is, and how both vary between domains, …". 반영 권고(한 구절).

### D6. 42%에 적격 기준의 단서 (R1)

- 4.5절은 적격 기준의 비대칭이 역방향 비중을 키웠을 수 있다고 적는데 초록과 결론은 42%를 단서 없이 쓴다. 권고: 결론에만 한 구절("a share that the eligibility criteria may have raised"). 초록은 단어 수 때문에 그대로.

### D7. 커버레터

- 셋째 문단이 초록과 거의 같은 문장 다섯 개를 되풀이한다. 권고: 대표 수치(g = +0.68)와 "열 개 조치 중 설계 기준급 0, moderate 4"만 남기고, "113편의 71%가 2020년 이후 발표" 한 문장으로 시의성을 넣는다. D1·D2 를 받아들이면 제목과 76% 문장도 함께 바뀐다.
- 날짜·호칭의 미국식 표기는 주신 예시 서식을 따른 것이어서 그대로 두었다.

### D8. 분량 절감 제안 (약 355단어, 내용 삭제라 제안으로만)
1. 3.7절 본문의 레버 열거 ↔ Table 4 중복: low 다섯 개의 열거를 표에 맡김(약 120단어)
2. 4.4절 앞부분 ↔ 3.2·3.6절 중복(MMAT 미충족 항목, 30편 병용): 함의만 남김(약 100단어)
3. "closed causal feedback loop" 부인과 engagement gradient 단서가 서론·4.2·Fig. 6 캡션에 반복(약 40단어)
4. GRADE 부인이 2.7·Table 4 주석·4.3 에 세 번(약 25단어)
5. 헬싱키 달리기 사례(3.3 ↔ 4.3)(약 70단어)

### D9. 사용자 파일의 사소한 것

- 표지의 소속 줄 "Seoul 04763, Korea" ↔ 교신 주소·커버레터 "Republic of Korea". 하나로 맞추기를 권한다(표지는 직접 만드신 파일이라 건드리지 않았다).

## 3. 채택하지 않은 것 (C)

| 지적 | 사유 |
|---|---|
| Table 1 의 출판 시기(26/80)와 Table S2 라벨로 센 값(25/81)이 1편 다름(R2) | Kuldna 등: 온라인 공개 2019, 권호 2020. 추출표는 2019, 서지는 APA 규칙대로 2020. 고치면 Table 1·3.2·3.6·4.5·Fig. 2 의 수치가 연쇄로 바뀌고 결론에는 영향이 없다. 비례 원칙에 따라 둠 |
| 3.3절의 Ba 등(2025)은 2020의 오기(Gemini) | 오류 아님. Ba 등(2025)도 수변 공원에서 음악을 재생한 현장실험(추출표 확인) |
| Table 2 주석 § 가 본문의 "one adjusted odds ratio"와 충돌(Gemini) | 충돌 아님. 2 × 2 빈도도 오즈비를 거쳐 변환. 표가 한 쪽에 빠듯해 주석을 늘리지 않음 |
| 커버레터의 "(Zhang, Ma, et al., 2025)" 에 a 를 붙일 것(Gemini) | 커버레터에는 서지 목록이 없어 a/b 구분이 필요 없음 |
| Table S2 의 "Sun et al. (2026)" 세 건에 a/b/c(R2) | 세 행은 Ref. 열의 [S91]–[S93] 으로 구별되고 제1저자도 다르다. 본문 서지에는 한 편뿐 |
| 키워드가 제목 단어와 겹침(R4) | 예시 LUP 리뷰 4편 모두 키워드가 제목 단어를 되풀이한다(게재 관행 우선) |
| lever ↔ action 용어 혼용(R2·Gemini) | 2.7절이 레버를 "설계자나 운영자가 바꿀 수 있는 조치"로 정의하고 Table 4 가 두 열로 대응시킨다 |
| 논의의 4.3(계획)과 4.4(측정) 순서를 서론 물음 순서로(R1·ChatGPT) | 절 이동은 범위가 크고 모순이 아니다 |
| 4.2절 "through soundscape appraisal" 이 매개로 읽힘(ChatGPT) | 같은 문단 첫 문장과 Fig. 6 캡션이 이미 부인. Fig. 6 의 구조 서술과 달라지면 안 됨 |
| κ 0.62 의 해석 구절, eventfulness 풀이, dB(C) 풀이, 서론의 forward 정의, 음환경/사운드스케이프 구분 문장(R5) | ISO 정의 문장이 이미 있고, 나머지는 분량 대비 이득이 작다 |
| Table 2·3·4 주석 보강(NR, "—", Promotes)(R5) | 세 표 모두 한 쪽에 빠듯하게 맞춰져 있어 주석을 늘리지 않음 |
| 4.3절 첫 문단 재구성, L2·L4 가 같은 대비에 기댄다는 주석(R1) | 재구성은 범위가 크다. 4.1절이 교락을 이미 밝힌다 |
| 단독 저자·단일 리뷰어를 커버레터에서 먼저 언급(R4) | 판단이 갈리는 사항. 원고 2.4·4.5절에 이미 있음 |

## 4. 기계 대조와 마감 점검

- 검증기 3종: `verify_en_sync.py` 문제 0 · `verify_manuscript.py` 누락 0 · `verify_consistency_v2.py` 통과.
- `verify_submission_folder.py` 문제 0: 03 초록·키워드 = 정본, 02 제목·선언문 = 정본, 04 문단 = 정본(OSF 주소만 가림), 표 4·그림 6·서지 97, 하이라이트·커버레터·초록의 수치가 모두 본문에 있음, 05 의 Table S2 113행 ↔ [S1]–[S113], 01·03·04·05 본문과 문서 속성에 저자 정보 없음, Fig 1–6 파일 = 원고 속 그림.
- Fig. 1 의 수치를 3.1절과 눈으로 대조: 2,073 / 757 / 1,316 / 189 / 6 / 183 / 86, 2,073 + 352 = 2,425 / 1,668 / 757(= 428 + 329) / 92(= 79 + 13) / 5 / 87 / 62, 113 + 9. 일치.
- Word 실측(04, 43쪽): Table 1–4 각각 한 쪽(주석 포함), 쪽 끝에 홀로 남은 제목 없음.
- 마감 게이트(새 검토자, 수정분만)와 Codex 수치 교차 대조: 아래 5절에 결과를 적는다.

## 5. 마감 게이트 결과

- 새 검토자(수정분의 앞뒤 문단과 합격 기준만 전달): **PASS(경미한 수정 권고 4건)**. 의도한 사실 정정 10건은 모두 근거 수치·본문·표와 일치(120+35=155, 88+23=111, 266=248+18, 88=24+64, 24/208=12%, 보행속도 세 편 모두 low, 네 예측구간 모두 0 포함, k=3·3·4 등). 금지 문체가 새로 들어간 곳 없음.
- 권고 4건은 모두 반영했다(`rewrite/final_review_gate_edits_20260920.json`): ① 4.5절 "Two features …" 뒤에 네 항목이 이어지던 영문 첫 문장 ② 4.3절 한글 "거리가 멀다" → "훨씬 높다"(영문과 방향 일치) ③ 3.3절 한글 "설명된다" → "설명될 수 있다"(영문과 세기 일치) ④ 2.1절 영문 "were added" → "were formed"(한글 "구성했다"와 일치).
- 반영 뒤 재확인: 검증기 3종 통과, `verify_submission_folder.py` 문제 0, Word 실측 04 = 43쪽·Table 1–4 각각 한 쪽·쪽 끝에 홀로 남은 제목 없음. 작업본 KO ver15·EN ver13(각 47쪽)도 같은 방식으로 정리.
- Codex 수치 교차 대조: 한 번 시도했으나 기본·예비 모델 모두 한도에 걸려 실행되지 않았다(16:51 KST 해제). 수치 대조는 R2 의 독립 재계산(Table 1·3·S2 재집계 포함)과 마감 게이트의 산술 확인으로 갈음했다.

## 6. 제출 체크리스트 (Editorial Manager)

| 항목 | 파일 | 확인 |
|---|---|---|
| Cover Letter | `00_Cover_Letter.docx` | 편집장 이름을 저널 사이트에서 제출 직전에 다시 확인 |
| Highlights | `01_Highlights.docx` | 5개, 85자 이내, 마침표로 끝나는 평서문 |
| Title Page (with author details) | `02_Title Page.docx` | 선언문 6개가 정본과 같음(CRediT·AI 선언 오늘 갱신) |
| Abstract | `03_Abstract.docx` | 249단어, 키워드 6개 |
| Manuscript (without author details) | `04_Manuscript_without author details.docx` | 43쪽, OSF 주소 가림, 문서 속성 비움 |
| Supplementary material | `05_Supplementary_material.docx` | 표 2개 |
| Figures | `Figure/Fig 1–6.png` | 330–600 dpi, 원고 속 그림과 동일 |
- 01·03·04·05 를 Word 에서 다시 저장하면 작성자 속성이 되살아난다. 그때는 `python _claude/finalize_submission_folder.py` 를 다시 돌린다.
- 게재 확정 전까지 OSF 프로젝트(osf.io/kpy2t)에 영문 자료 묶음을 올려야 한다(Data availability 문장의 약속).

## 7. 결정 반영 기록 (2026-09-20 오후, 사용자 "너의 권고대로 수정해")

결정 목록 D1–D9 를 모두 권고안대로 반영했다. 한·영 짝 수정 15건은 `rewrite/final_review_decisions_20260920.json`.

| 항목 | 반영 내용 | 바뀐 파일 |
|---|---|---|
| D1 제목 | *Soundscape and observable behaviour in urban open space: a systematic review and meta-analysis of evidence in both directions* | 정본(KO·EN), 00 커버레터, 02 표지, 05 보충자료 머리(글자만 교체) |
| D2 하이라이트 | 2·4·5번 교체 → 이후 사용자 질문에 따라 다섯 개 모두 게재 관행에 맞춰 재작성(아래) | 01 |
| D3 초록 | 부록 A 의 249단어 본으로(순방향 한정 76%, pooled walking-speed, preregistered) | 정본(KO·EN), 03(글자만 교체) |
| D4 결론의 조치 | Table 4 의 Moderate 네 가지로 맞춤, 회화 간섭은 "검증할 가설". 4.3절 "worth applying" → "worth testing" | 정본, 04 |
| D5 서론 첫 물음 | "how consistently the reported findings run in the hypothesised direction" 추가 | 정본, 04 |
| D6 42% 단서 | 결론에 "although the eligibility criteria may have raised that share" | 정본, 04 |
| D7 커버레터 | 셋째 문단 압축(수치는 g = +0.68 과 조치 10·4 만), 합성의 세 갈래를 2.1절과 같게, 시의성 한 문장(71%가 2020년 이후), "is well suited to" | 00 |
| D8 분량 | 안전한 것만 적용: 3.3 헬싱키 문장, 3.7 low 레버 문장의 꼬리(Table 4 주석과 같은 말), 4.3 의 GRADE 부인, 4.4 의 결과 되풀이 압축 | 정본, 04 |
| D9 표지 소속 | "Seoul 04763, Korea" → "Republic of Korea" | 02(글자만), 정본 |

- D8 에서 적용하지 않은 것: 3.7절의 레버별 인용 열거(Table 4 에는 연구 이름이 없어 본문 인용이 레버–연구를 잇는 유일한 자리), "closed causal feedback loop" 부인(서론·4.2·Fig. 6 캡션 각 한 번으로 실제 중복이 작음). 그래서 절감은 약 90단어에 그쳤고, D4–D6 의 추가분과 상쇄돼 영문 전체는 12,026 → 12,010단어다.
- 키워드는 그대로 두었다(예시 LUP 리뷰 4편 모두 키워드가 제목 단어를 되풀이한다).
- 커버레터·하이라이트는 생성 스크립트로 다시 만들었다. 다시 만들기 전에, 같은 스크립트가 기존 파일을 바이트 단위로 재현하는지 확인했다(수작업 편집 없음).
- 반영 뒤 확인: 검증기 3종 통과, `verify_submission_folder.py` 문제 0(초록 249단어, 하이라이트 [81, 66, 82, 79, 78]자, 00·01·03 의 수치 모두 본문에 있음, 익명성, 그림 일치), 제출 파일 어디에도 옛 제목 없음, Word 실측 04 = 43쪽·Table 1–4 각각 한 쪽.
- 결정 반영분의 마감 게이트(새 검토자, 수정분만): **PASS(경미한 수정 권고)**. 수치·표 정합은 전부 통과(113 · 76% = 110/144 · g = +0.68 · r = +0.36 · 42% = 88/208 · ten/four · 71%, 결론의 네 조치 = Table 4 의 L4·L1·L2·L3, L10 = 3편·Low). 지적 다섯 건을 모두 반영했다(`rewrite/final_review_gate2_edits_20260920.json`).

| # | 게이트 지적 | 반영 |
|---|---|---|
| ① 필수 | 4.4절 압축문이 무작위배정 두 편의 low 사유를 표본·무응답·교란 미보고와 "같은 이유"로 만들었다(3.2절은 무작위화·기저 동등성·눈가림) | "… were rated low because randomisation, baseline equivalence and blinding were not described (Section 3.2)." |
| ② | 초록 마지막 문장만 나머지 Moderate 세 조치를 "가설"로 낮춰 새 결론·Table 4 주석과 어긋남 | "… is the most defensible of these, and all four should be monitored in use rather than prescribed." (249단어 그대로) |
| ③ | 결론이 새로 올린 자연음(L2)·정온 경로(L3)를 4.3절이 다루지 않음 | 4.3절 넷째 문단 앞에 한 문장: 두 조치도 moderate 이고 각각 사회적 상호작용과 경로 선택의 근거에 기댄다(Table 4) |
| ④ | 제목에서 evidence map 이 빠져 2.5절의 "the evidence map" 이 도입 없이 남음 | "for an evidence map of behavioural domain by sound source" |
| ⑤ | 결론 42% 문장의 느슨한 등위 연결, 4.3절 "considerations are worth testing" | 두 문장으로 나눔 · "Speech interference is worth testing as a siting criterion …" |

- **하이라이트 재작성(사용자 질문: "Of the condition contrasts" 같은 앞세운 한정구와 세미콜론이 일반적인가)**: 예시 LUP 리뷰 4편의 하이라이트 21개를 확인했다. 모두 주어로 시작하는 평서문 한 문장이고 마침표로 끝나며, 세미콜론은 한 번도 쓰이지 않았고(두 사실은 and·but·while 로 연결), "Of the …," 식으로 한정구를 앞세운 것도 없다. 통계량을 넣은 것도 없다. 이에 맞춰 다섯 개를 다시 썼다(각 85자 이하, 마침표 포함).
  1. 113 studies on sound and observable behaviour were synthesised in both directions. (82)
  2. Most findings from sound to behaviour (76%) ran in the hypothesised direction. (78)
  3. Only social interaction showed a pooled difference between acoustic conditions. (79)
  4. 42% of the evidence ran from activity to the acoustic environment or soundscape. (80)
  5. Four of ten planning actions had moderate support, and none met a design standard. (82)
- 최종 확인: 검증기 3종 통과, `verify_submission_folder.py` 문제 0(초록 249단어, 하이라이트 [82, 78, 79, 80, 82]자), Word 실측 04 = 43쪽·Table 1–4 각각 한 쪽.
- 최종 빌드: `Manuscript_KO_20260920_ver17.docx` · `Manuscript_EN_20260920_ver15.docx`.

## 부록 A. 초록 제안 전문 (249단어)

Sound shapes how public space is used, yet planning has addressed it mainly through health-based noise limits. Soundscape research reframed sound as an acoustic environment perceived in context, but its outcomes remain largely perceptual, and what people are observed to do in such places has not been synthesised across behavioural domains. Activity and occupancy also generate sound, a direction usually left out. This review covers both directions and judges how strongly the evidence supports the planning actions that follow. A preregistered systematic review with meta-analysis drew on 113 studies of urban and landscape public space treating the acoustic environment as exposure or outcome. Most forward-direction findings that could be judged (76%) ran as hypothesised, although a tally says nothing about effect size. Among the clusters contrasting acoustic conditions, only social interaction gave a pooled effect distinguishable from zero (g = +0.68), which depended on individual studies. The pooled sound–behaviour correlation (r = +0.36) was exploratory, and no prediction interval excluded zero. The pooled walking-speed estimate rested entirely on studies of low methodological quality, mostly using headphone-delivered audio. Of the evidence classified by direction, 42% ran from activity to the acoustic environment or the soundscape, and sensing supplemented rather than replaced surveys and observation. None of ten planning actions was strong enough to serve as a design standard, and four were moderately supported. Controlling mechanical and maintenance noise where social interaction is intended is the most defensible of these, and the rest should be treated as hypotheses to be monitored.
