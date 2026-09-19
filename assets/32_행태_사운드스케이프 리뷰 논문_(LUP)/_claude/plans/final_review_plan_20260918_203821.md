# paper32 — 영문 번역 전 최종 검토 계획 (2026-09-18 20:40 KST)

> 기준 원고: 사용자 갱신본 `01_논문작업/Manuscript_KO_20260918_ver1.docx`(18:20 저장) = md 정본 `Manuscript_KO.md`(커밋 `de3bc0d`) + 서식 변경 1건
> 목표 저널: Landscape and Urban Planning(Review Article, 이중 익명 심사) · 분량 절감·영문 번역은 이번 범위 밖

## Context

- **ver1 대조 결과**: 커밋본과 사용자 저장본을 문단·표·캡션 단위로 대조 → 본문 변경 0건, 서식 변경 1건(Table 1 주석과 Fig. 2 캡션 사이 빈 문단 삭제), 나머지는 Word 재저장(styles·settings). 문장은 md 정본과 같으므로 md를 검토 대상으로 삼는다. 서식 변경은 4단계 재빌드 때 빌더에서 처리한다(`build_docx.py:286`이 템플릿의 "표 주석 뒤 빈 문단 견본"을 요구하므로 ver1을 템플릿으로 바꾸면 빌드가 실패한다 — 템플릿 교체가 아니라 빌더 옵션으로 구현).
- **9/17 최종 검토의 이월분**: 9/17 검토(`_claude/plans/final_review_plan_20260917_223454.md` → `_claude/review/final_review_report_20260917.md`)의 A급 5건은 9/18 작업으로 해소했다. 그러나 원고가 크게 바뀌었고(코퍼스 98→113, MA4 k=7, 2.4·2.7·2.9·4.6·초록·결론 재작성, 참고문헌 55) B(구조)·C(문체)·§5(투고 형식)·§7 결정 다수가 미반영이다. 오늘 확인한 잔존:
  - 제목 "…a systematic review and meta-analysis of forward and reverse pathways"(B1)
  - 초록에 등록번호·적격 기준·목적 문장 없음(B2)
  - 1.5 기존 리뷰 평가가 두 편 언급에 그침 — LUP 필수 요건(B3)
  - 4.1이 개념 틀로 시작, 선행연구 비교·기전 소절 없음, 4.2에 RQ1 해석 3문단(B6·D6)
  - Table 1 설계·세팅 분류가 부록 B와 다른 체계(Table 1: Mixed 39·Survey 29·Field obs 8·Sensor 6·Other 5 / 부록 B: Mixed 38·Survey 25·Observation 13·Qualitative 10·Quasi 2·NR 1, Sensor 범주 없음; 세팅 †복수 집계 vs 단일)(§4 #1·#2)
  - 문체: "아니라" 14곳, 서수 나열 4세트, "해서는 안" 2곳, 4.5 "투입 대비 효과가 큰"(C)
  - 소리–행태 상관 클러스터 부호 규칙(방법 심사 M1, `deviation_log.md` "계류")
  - I² 산출식 미명시(#8), Cao & Kang 반올림(#10), `deviation_log.md`·공개 예정 파일의 구버전 수치(#11)
  - 투고 형식: 하이라이트·생성형 AI 선언(D8)·자료 저장소(D7)·APA 변환·익명화·키워드(§5)
- **9/18 작업 기록의 미결 후보**(`_claude/plans/add_unretrieved_fulltexts_20260918.md`): "나중에 일괄 점검"·"재판정 대상 예약"으로 적힌 항목(950 재판정, 186↔194 상반 판정, 104/123/80 표본 공유, 709 보행속도 클러스터 적합성, Korpilo 2025 출처 편입 등)이 실제로 닫혔는지 기록만으로는 확정할 수 없다 → 1단계에서 먼저 재실측. 미결이면 k·표·PRISMA 흐름을 바꾸므로 검토보다 앞서 처리한다.
- **포함 연구 113편의 서지**: 참고문헌 55건 가운데 포함 연구는 약 33편뿐이고, 부록 B는 저자–연도 라벨만 있어 약 80편은 원고 어디에도 서지가 없다. PRISMA 2020 항목 17과 LUP "분석 포함 문헌 표시"(APA §6.26) 요건에 걸린다. 본문 참고문헌 편입(+80건) vs 보충 목록은 구조 결정이므로 번역 전에 정한다(D11). 서지 자료는 `_claude/fulltext/appendix_b_crossref_all.json`에 있다.
- **의도**: 영문 번역 전에 한글 정본을 내용·구조·형식 면에서 확정한다. 번역 후에는 분량 절감·APA 변환·서식·영문 부속물만 남게 한다.
- **비교 기준**: `_claude/review/lup_review_conventions_20260917.md`(9/17 Guide for Authors 확인 + LUP 리뷰 5편 구조표). 단 **그림 규격(artwork) 행이 없어** 1회 브라우저 확인으로 보강한다.

## 범위 밖

- 단어 수 절감 · 영문 번역 · 참고문헌 APA 저자–연도 변환(번역 후 서식 단계에서 스크립트로; 단어 수에 영향, 한글본은 번호 인용이 대조에 유리 → D10) · 한글 docx 서식 정합(사용자 열람용, 4단계 재빌드에서만) · PRISMA 체크리스트의 쪽·행 기재(영문 확정 후; 지금은 항목 소재 대조까지)

## 단계

### 1. 재실측·이월 대조·선행 수정 (검토 전 선행, 약 3–4시간 — 1e 포함)

**1a. 9/18 미결 코퍼스 항목 재실측(먼저)** — 위 후보 각각을 `newft_final*/verdict.csv`·`adjudication_log.md`·`corpus_v4_verdicts.csv`·`ma/ma_update_effects.csv`·`ma_correlation_input.csv`로 확인해 ✅닫힘 / 🔁미결 판정. 미결이 MA 입력·코퍼스를 바꾸면 **2단계 전에** 파이프라인 재실행(`integrate_newft_into_corpus.py --downstream` 경로) → 2.9·OSF 갱신본과의 정합 재확인. 바꾸지 않으면 기록만.

**1b. 검토 전 확정 수정(결정 불요·기계적)** — Table 1을 부록 B와 같은 분류 체계로 재생성(`rebuild_table1.py` 설계·세팅 코딩을 추출표 통제어휘와 일치, 복수 세팅은 주석에 명시) → 검토자들이 보는 표가 확정본이 되게 한다. 수치 검증 스크립트 통과.

**1c. 9/17 지적 이월 대조표** — 보고서 A1–A5·B1–B7·C·§4 #1–12·§5·§7 D1–D9 + `referee_methods_20260917.md` M1–M9·Minor + `referee_planning_20260917.md` + `style_ai_tone_audit_20260917.md` 191행. 항목마다 현재 md 대비 **✅해소 / 🔁잔존 / ⊘무효** + 근거 줄 번호(기계 검색 가능분은 스크립트). 산출 `_claude/review/carryover_20260918_*.md`. 잔존은 3단계 통합 목록에 그대로(silent drop 금지).

**1d. 그림 규격 보강** — LUP Guide for Authors artwork 절 1회 브라우저 확인 → 관례표에 행 추가(형식·해상도·컬럼 폭·컬러) → `figures/` 8종 실측(픽셀·dpi·폭) 대조. 비교 리뷰 5편의 그림 수 1–7 대비 8종 → 통합 후보는 3단계 결정으로.

**1e. 논의(4장) 재배치 — D6 확정(사용자 결정 2026-09-18: "지금 재배치 후 검토")** — LUP 관례 순서로 재구성한 뒤 심사자 검토는 재배치본을 대상으로 한 번만 한다.
- 새 순서(안): 4.1 Main findings(RQ1–RQ4 순 요약 + 선행 리뷰·1차 연구와 비교, 기전 — **신규 집필**: Wang 등[15] 신체활동 결론, Zhang 등[14] 경관–지각 메타분석, 현장 개입 연구[18]·[34]·[37] 등 기존 서지 우선, 새 인용은 Crossref 확인 후) · 4.2 Interpretation of the meta-analytic clusters(현 4.2의 RQ1 해석 3문단 + 취약성·이질성) · 4.3 Reciprocal evidence framework(현 4.1, 문헌 기반 개념 모형임을 명시) · 4.4 Strength of evidence for planning actions and implications(현 4.2 RQ4 부분 + 현 4.3 통합) · 4.5 Methodological implications(현 4.4) · 4.6 Limitations(현 4.6) · 4.7 Research agenda(현 4.5, 여섯 항목을 2–3문단으로).
- 구현: 문단 이동은 스크립트(`_claude/restructure_discussion_20260918.py`, 앵커 정확히 1회 매칭 assert)로, 신규 문단은 같은 스크립트에 텍스트로. 절 번호 참조(본문·표 주석·2.8 "3.x절"·"4.x절")를 전수 갱신하고 `grep`으로 잔존 0 확인. 초록·결론과의 중복은 여기서 함께 정리.
- 산출 후 사용자에게 재배치본 diff 요지를 보고(승인 게이트) → 2단계 검토 착수. 수치 검증 스크립트 재통과.

### 2. 바뀐 본문에 대한 신규 다축 검토 (병렬 · 외부 모델 대기 포함 약 2–3시간)

**2a. Claude 내부 fresh 서브에이전트 2개(Opus, 읽기 전용, 서로 독립)**
- 계획·조경 심사자: 독창성·필요성 진술, 기존 리뷰 평가(B3), 서론 논증 사슬, 논의 구성(관례표 §4 순서), Fig. 8 개념 틀 위상, 계획 함의(4.3·Table 4)의 구체성·근거 강도, 결론, LUP 독자에게 주는 것.
- SR·MA 방법 심사자: PRISMA 2020 본문 27·초록 12 항목 **소재 대조**(어느 절에 있는가/없는가) + **PRISMA-S** 검색 보고(DB별 건수·중복 제거 방법·검색식 검토·인용 추적 절차·검색 기준일 진술), 2.9 편차 완전성(OSF 갱신본 대조), 클러스터 잔존 문제(M1 부호·M2 분석 단위), 민감도·예측구간 보고, 수치 재계산 표본.
- 출력: LUP 심사 보고서 형식(총평 → Major → Minor), 이슈마다 위치·원문·근거·수정안·심각도. 한글.

**2b. 외부 모델 — macmini broker 왕복**(`~/.claude/scripts/mm_request.py --surface … --files`; 이 기기는 sendreceive라 로컬 inbox 전파 OK, macmini 연결 확인. 원고는 macmini 경로 `/Users/hyunbin/Research/assets/32_…/01_논문작업/Manuscript_KO.md` 지목 + 핵심 발췌 동봉)
- **ChatGPT**(GPT-5.6 Sol, 사고수준 최상): LUP 심사자 시뮬레이션 — 게재 판정·Major 5개·거절 사유 후보. 비코드 판정 레인.
- **Gemini**(롱컨텍스트): 원고 전문+부록+표·캡션 전수 → 절 간 모순, 용어 혼용, 수치 불일치, 번역 시 모호해질 문장. 근거 줄 인용 필수.
- **Codex**(xhigh, read-only): 수치 독립 재검증 — 원 추출값(`fulltext/effect_sizes_all.csv`·`ma/ma_update_effects.csv`)에서 변환(Hedges g·Chinn·Fisher z)부터 REML+HK·PI까지 재계산 → Table 2·3·본문·초록 대조(순환 검증 회피: `ma_*_input.csv`는 대조용). **판정 기준**: 원고 표기 자릿수에서 일치, 반올림 경계는 원값 4자리를 함께 보고(#10 Cao & Kang 유형). Table 1·부록 B·`figures/fig_data.json` 집계 재현, 인용 번호 무결성, `verify_manuscript.py`의 맥락 없는 수치 검사 결함에 대한 절 맥락 검사 패치 제안. (인증·스크래핑 코드 없음 → cyber 가드 해당 없음)
- 실패 = 생략 금지: `--mode wait`로 회수·재호출. 끝내 미응답이면 Claude 서브에이전트로 대체하고 보고서에 기록.

**2c. Claude 직접(원자료 대조 담당)**
- 문체·AI 투 전수: 메모리 금지 목록(`feedback-manuscript-no-ai-tone`) + 9/17 패턴(대칭문·메타 서술·헤지 불일치·반복 주장 19종) 문장 단위 표시.
- 용어 통일표 18종 확정 + 번역 대비 용어집(KO→EN, `fulltext/en_expression_bank.md` 갱신, 격언형 6개 제외 표시).
- 결과에 없는데 논의에서 처음 나오는 사실(B5) 재점검, RQ1–RQ4 ↔ 방법 ↔ 결과 ↔ 논의 ↔ 결론 대응표.
- 표·그림 캡션 자립성, Fig. 7 범주(#12).
- **익명화 점검**: 부록 B의 "Jo & Jeon (2020)" 라벨, 4.6 "저자 본인의 연구 1편", 선언부·OSF 링크(등록본에 저자명) → 익명 원고에서의 처리 방식 초안.

### 3. 통합 이슈 목록 + 결정 요청 (Claude, 약 1시간)

- 1c·2a·2b·2c를 **하나의 표**로: 위치 · 원문 · 근거 · 수정안 · 심각도(A 반드시 / B 권장 / C 선택) · 출처(검토자). 모델 간 상충은 Claude가 원자료로 판정하고 근거를 적는다(환각 회피).
- **결정 요청 목록(초안 동봉, 한 번에 결정)**:
  - (D6는 1e에서 확정·수행 — 심사 의견은 재배치본의 세부 조정에만 사용)
  - B1 제목 대안 2–3개
  - D11 포함 연구 113편 서지: 본문 참고문헌 편입(APA §6.26 표시) vs 보충 목록
  - M1 상관 클러스터: 유지 + "공통 유의성(valence) 없는 연관 크기"임을 3.4·4.6에 한 문장 명시(권장, 수치 불변) vs 유의성별 재코딩(수치 변경)
  - D7 자료 저장소(OSF 프로젝트 vs Zenodo/Mendeley) — 선택에 따라 Data availability 문장·공개 패키지(#11 구버전 수치 갱신 포함) 4단계에서 생성
  - D8 생성형 AI 선언 방침(무엇을 선언할지; 문안은 영문 확정 후)
  - 하이라이트 5개 **국문 초안**·키워드 후보(영문은 번역 후)
  - 보충자료 구성(부록 A·B를 Appendix로 유지 vs Supplementary S1·S2), 그림 통합 후보, D10 APA 변환 시점
- 산출: `_claude/review/final_review_report_20260918_*.md` + 사용자 열람용 PDF 쌍(`md2pdf` 규칙) · PRISMA 2020·PRISMA-S 항목 소재 대조표 `_claude/review/prisma_item_map_*.md`(체크리스트 문서화는 영문 후).

### 4. 승인 수정 반영 → 재빌드 → 게이트 → 커밋 (승인 범위에 따라 2–4시간)

- 승인 항목만 스크립트(`_claude/update_manuscript_final_20260918.py`, 치환 정확히 1회 assert)로 md 반영. 표는 생성 스크립트 수정 후 재생성본 교체(수치 하드코딩 금지). 새 인용은 Crossref 확인 후 `insert_citations.py`. D11 결정에 따라 포함 연구 서지 생성(`appendix_b_crossref_all.json` → Vancouver, `build_numbered_refs.py` 함수 재사용).
- 빌더: ver1의 서식 변경을 `build_docx.py` 옵션으로 구현(표 주석 바로 뒤에 그림 캡션이 오면 빈 문단 생략), 템플릿 ver3 유지. 새 빌드는 새 ver 번호(ver1 덮어쓰지 않음).
- 투고 부속물 초안(국문·방침): `01_논문작업/submission/`.
- 검증: `verify_manuscript.py`·`verify_consistency_v2.py`(보조) + Codex 절 맥락 수치 대조(주 검증; 2b 패치 반영) + `insert_citations.py --dry-run` + 빌드 docx ↔ md 문단 대조 + fresh 게이트 에이전트(diff+합격기준). 게이트 지적의 해소 판정자 = Claude(원자료 대조, 근거 기록), 미해소는 보고서에 남긴다.
- pathspec 커밋(push는 요청 시만) · `_claude/plans/` 로그·메모리 갱신.

## 산출물

- `_claude/plans/final_review_plan_20260918_*.md`(이 계획 사본) · `_claude/review/carryover_20260918_*.md` · 관례표 artwork 행
- `_claude/review/referee_planning_20260918_*.md` · `referee_methods_20260918_*.md` · 외부 회신 3건(`review/external_{chatgpt,gemini,codex}_*.md`)
- `_claude/review/final_review_report_20260918_*.md`(+PDF) · `prisma_item_map_*.md` · 용어집 갱신
- 수정 반영된 `Manuscript_KO.md` · 새 빌드 docx · `01_논문작업/submission/` 초안

## 검증 방법 (end-to-end)

1. 1a: 후보 항목 전부에 ✅/🔁 판정과 근거 파일·행. 🔁가 MA·코퍼스를 바꿨으면 `verify_consistency_v2.py` 17항목 재통과 + OSF 갱신본과 2.9 대조 기록.
2. 1b·1c·1e: Table 1 = 부록 B 집계 재현(스크립트) · 이월 대조표 항목 수 = 원천 4문서 항목 수(누락 0) · 재배치 후 절 번호 참조 잔존 0(`grep "4\.[1-7]절"` 전수 대조), 문단 유실 0(재배치 전후 문단 집합 비교), 사용자 승인 기록.
3. 2: 검토자 5개 회신 확보(대체 시 기록) · Codex 재계산 대조표에 전 항목 "일치/경계(원값 병기)/불일치" 판정, 불일치 0 또는 수정안.
4. 3: 통합 표의 A급 전 항목에 수정안, 결정 항목마다 초안·권장.
5. 4: 인용 1..N 연속·미인용 0 · 빌드 docx ↔ md 문단 차이 0(캡션·참고문헌·부록 제외 규칙 명시) · 게이트 지적 해소 기록 · 커밋 SHA.

## 지키는 제약

- 수치 하드코딩 금지 · 인용은 Crossref 확인분만 · docx 직접 편집 금지 · `git add -A` 금지 · push 요청 시만
- 2.4의 AI 공개 문장 + 9/18 추가한 2.4·4.6 "AI 보조 평가" 2곳 외 AI 언급 추가 금지(선언부는 별도 절)
- 한글 산문, 긴 대시·격언형·"A가 아니라 B"·"~해서는 안 된다" 금지, 제목·표·그림·캡션은 영문
- 외부 모델에는 원고·표·데이터 파일만(인증·credential 파일 없음), 라이브 표면 조작 스크립트 검증 실행 금지
- OSF 필드 재저장 금지(`&`→`&amp;` 이중 이스케이프) · ver1 docx 덮어쓰지 않음 · 저널 규정은 원문 페이지로 확인, 파일 내려받기는 사전 허락

---
## 진행 기록 (실행 로그)

### 1단계 (9/18 20:40–21:4x KST)
- ✅ 1a: 9/18 기록 미결 후보 재실측 — 950·186↔194·137·1074 조정 확정, "재확인 대상" 19편 전부 재판정 50편 포함, 80/104/123 = D5-5(80 주분석·104 overlap·123 서술), 709 = MA1 민감도 전용, Korpilo 2025 = 추가 안 함(사용자 위임 권장안). 코퍼스·MA 입력 변경 없음.
- ✅ 1b: `build_tables_en.py` table1() 을 table1_v2.csv 코딩값 기준으로 패치 → `table1_en.md` 재생성 → `unify_table1_20260918.py` 로 원고 Table 1 설계·세팅 블록·3.2 문장·주석 교체(설계 Mixed 38·Survey 25·Field/natural 21·Observation 13(센서 6 포함)·Qualitative 10·Lab 5·NR 1 / 세팅 단일 범주 Street 40·Park 33·Mixed 12·Square 8·Campus 5·Lab 5·Recreation 4·Residential 3·Waterfront 3). verify 2종 통과.
- ✅ 1c: `review/carryover_20260918.md`(fresh 에이전트) — 238항목: ✅32 🔁196 ⊘1 ❓9. A급 잔존 20건(CA-01~19 + NEW-1). NEW-1(4.4 "22편" ↔ 3.7 "30편")은 1e 에서 정정.
- ✅ 1d: LUP Guide for Authors 브라우저 재확인(리뷰 6,000–10,000 단어·APA 6판 §6.26·기존 리뷰 평가 의무) + Elsevier artwork 규격 → `lup_review_conventions_20260917.md` 에 2행 추가. 그림 실측: matplotlib 8종 = 300 dpi PNG(136–159 mm) + 벡터 PDF 보유 → PDF 제출로 충족 · 사용자 재작도 Fig1·Fig6(=원고 Fig. 8) PNG 2047×1628·150 dpi(190 mm 기준 274–286 dpi) → 조합 그림 500 dpi 미달 → 투고 시 pptx → PDF 내보내기 필요(3단계 결정 목록).
- ✅ 1e: `restructure_discussion_20260918.py` — 4.1 신규(요약+[14][15][16] 비교+기전) · 4.2 해석(서수 제거) · 4.3 개념 틀(옛 4.1) · 4.4 레버+함의(옛 4.2 첫 문단+Table 4+옛 4.3) · 4.5 방법론(옛 4.4, 병용 22→30편 정정) · 4.6 한계 · 4.7 의제(옛 4.5, 3문단). 절 참조 4.4절→4.5절 갱신, 결론 중복 부인 삭제+RQ3 문장. 문단 유실 0. verify 2종 통과. → 사용자 승인 게이트 대기.

### 2단계 (9/18 21:10–22:3x KST)
- 커밋 ed5e4d6(1단계) 기준으로 5축 검토: 내부 계획 심사자·방법 심사자(+PRISMA 항목 소재표) / 외부 3레인 실패(Codex 한도 락·ChatGPT captcha+컴포저 선점·Gemini 프롬프트/첨부 미전달, `review/external_lanes_failed_20260918.md`) → Claude 대체 3(수치 재검증·편집자 판정·정합성 전수). 판정: 5축 모두 major revision. 수치 재계산 전 항목 일치.
- 2c: 문체 스캔·용어 스캔·익명화 스캔·번역 용어집(`fulltext/en_expression_bank.md` §4) 작성.
- 결정 불요 정정 적용: `fix_ma_inputs_20260918.py`(532 군당 n 원문값·Moser n 250·⑤ 532 행 삭제) + MA 파이프라인 재실행 · `manuscript_facts.py` 분류기(단위어 머리말 3단어) · `style_pass_20260918.py`(22건) · `apply_numeric_fixes_20260918.py`(Table 2·3 교체, 3.4·3.5·3.2·2.7·4.2·4.6·3.1, design_matrix L9) · `insert_citations.py` 재번호. verify 2종 통과. docx `Manuscript_KO_20260918_ver2.docx`(ver1 보존).
- ⚠️ 도구 교훈: Bash heredoc 안의 Python 문자열에서 `\b` 가 백스페이스(0x08)로 들어감 → 정규식 포함 스크립트는 Write 도구로 작성. `manuscript_facts.py` 의 0x08 12개를 bytes([92,98]) 치환으로 복구.

### 3단계 (9/18 22:3x KST)
- 통합 보고서 `review/final_review_report_20260918.md`(+PDF) · 결정 초안 `review/decisions_draft_20260918.md`(+PDF). 결정 12건(D1 상관 클러스터 · D2 96편 서술 종합 · D3 제목 · D4 RQ4 결과 절 · D5 근거 강도 규칙 · D6 AI 절차·선언 · D7 서지 · D8 역방향 분해 · D9 설계효과 민감도 · D10 저장소 · D11 그림·표 · D12 10% 재스크리닝) → 사용자 결정 대기.

### 4단계 (9/18 22:4x–23:1x KST · 사용자 "일단 권장대로 해" + 비례 수정·AI 노출 최소 방침)
- ✅ 4A `update_manuscript_final_20260918.py`: 제목(D-A 대안 1 변형) · 초록 PRISMA-A(D-B) · 1.3/1.5 선행 리뷰 평가 · 2.2/2.3/2.4/2.7/2.8/2.9 정정(편차 10건·규칙 명문화·L7 mixed) · 3.9→3.10 Planning levers 신설(D-L, Table 4 이동·"How to test locally" 열) · 4.4 재명명 · 4.6 추가 · 선언부(AI 선언 최소·Data availability OSF) · Table 1 Country 블록 삭제 · Table 2/3 각주·행 추가 · 인용 6건 추가(61건). κ 문장 등 AI 추가 언급은 사용자 방침으로 제거.
- ✅ 4B(D2·D8·D-M·D-J) `update_manuscript_direction_20260918.py`: 방향 코딩(서브에이전트 4배치 → `fulltext/direction_coding/direction_coding_merged.csv` 266행/113편, 코딩북 `CODEBOOK_20260918.md`, 사용자 검토용 `direction_coding_review_20260918_225754.xlsx`) → 3.4 "Direction of reported findings" 신설(순방향 판정 144건 중 지지 110(76%)·반대 8·무관 18·혼재 8, 주분석 17편 제외 76%, MMAT high 89/moderate 65/low 78, 역방향 107건 중 지지 90(84%)) · 3.4~3.9 → 3.5~3.10 재번호(절 참조 12건) · 2.7 제목 "Synthesis and meta-analysis"+방향 집계 방법 문단(SWiM Campbell 2020 인용) · 2.9 문장 · 3.7 "연구–도메인 조합" 개명+연구 단위 39편(35%)/53편(47%)+역방향 88건 분해(음향 12·둘 다 12·평가 64, 좁은 정의 24/208=12%) · 초록·4.1·4.6·5장 · Fig. 7 기타 열(31건)+셀 괄호(가설 방향 수) · 3.10 Appendix C 연결.
- ✅ 4C(D-C 서지) `build_appendix.py`+`insert_citations.py`: Table B1 "Ref." 열 · 미인용 포함 연구 84건 Crossref 편입(부록 토큰도 번호 부여) · Crossref 미등록 2편 직접 표기(Beeco 2011 JPRA 29(4):72-88 · Alishahi 2021 IJHCUM 6(1):11-28) · 저자 오류 보정 7건(602·709·1191·1202·1242·OAS0041·OAS0157) · Appendix C 레버–연구 대응(design_matrix_v2.csv) · 참고문헌 61 → 146건(첫 등장 순 재번호, 무결성 통과).
- ✅ 4D(D11 그림) `update_figures_merge_20260918.py`: 8종 → 6종 — Fig. 5 = (a) 방향 + (b) 증거 지도(`Fig4_DirectionMap`), Fig. 2(c) 측정 방법(`make_fig7_geo_time.py`), 개념 틀 Fig. 8 → Fig. 6. 구 파일은 `figures/old/`. 캡션·README·verify 목록 갱신.
- ✅ 4E(D-P 보충자료) `build_supplementary_20260918.py` → `01_논문작업/supplementary/Supplementary_S1-S3_*.xlsx`(S1 효과 입력 24+9월 갱신 18 · S2 전문 배제 148건 제목 148/148 · S3 MMAT 문항 113편) + 2.7/3.1/3.3 참조 문장. S4 PRISMA 체크리스트 = 영문 확정 후.
- ✅ 빌더: 표 주석 바로 뒤 그림이면 빈 문단 생략(사용자 ver1 서식) → `Manuscript_KO_20260918_ver3.docx`(문단 366·표 6·그림 6·참고문헌 146). verify_manuscript ✅ · verify_consistency 17/17 ✅ · 인용 dry-run 재번호 0.
- 🔁 사용자 몫: ① Fig. 1(`01_논문작업/Figure.pptx`) 보조 검색 2건을 미확보에서 스크리닝 배제로 옮기기(4.6 문장은 옮긴 뒤 갱신) ② Fig. 6 개념 틀에 행태 → 평가 화살표(D8) ③ 방향 코딩 검토 시트 확인(수정 시 `update_manuscript_direction_20260918.py` 재실행으로 수치 재계산) ④ 10% 재스크리닝 시트(`screening/rescreen10/rescreen10_sheet_20260917_231825.xlsx`).
- ⏭ 번역 단계 이월: D-I 익명화(`--anonymous` 빌더 옵션·표지 파일) · D-Q APA 변환 · S4 체크리스트 · 하이라이트/키워드 영문 · 분량 절감 · 포함 문헌 * 표시.
- ✅ 게이트(fresh Opus, 7기준 재계산): A 0건 · B 3건 — ① 3.4 조합 수(155/111)와 3.7(248) 불일치 설명 없음 → 양방향 연구 이중 계수 문장 추가(순 35·역 23) ② 초록·4.1 투표 계수 한정 없음 → 짧은 한정구 추가 ③ `table1_v2.csv` study 원시 라벨 20건·941 연도(2023↔2024)는 중간 파일 문제로 원고 무영향(B1 은 lookup 라벨·참고문헌 연도 정렬) → 미수정 기록. 기준 1~7 통과(수치·절 참조 38건·그림 순서·서지 146 무결·표현 제약). 반영 후 verify 2종 재통과 · docx ver3 재빌드.
- ✅ D12 10% 재스크리닝(9/19 09:1x): 사용자가 국문 번역 시트(`screening/rescreen10/rescreen10_sheet_KO_20260918_235400.xlsx`, 132건 제목·초록 완역 열 추가)로 판정 — 넘김 vs 배제 일치율 91.7% · κ 0.62 [0.41, 0.84] · PABAK 0.83 · 불일치 11건 전부 원 판정 넘김 → 재판정 배제(최종 포함 3·배제 7·미확보 1), 원 판정 배제 110건은 뒤집힘 0. 배제 코드는 선택 입력으로 전환(`rescreen10_agreement.py`). `update_manuscript_rescreen_20260919.py` 로 2.4·3.1·2.9·4.6 반영, 참값 파일 `answerkey/`. ⚠️ 9/18 OSF 갱신본에는 '재스크리닝 미수행'으로 공개돼 있음 → 다음 OSF 갱신 때 정정(사용자 결정).
- ✅ D11·D8 사용자 작도 그림 2건(9/19 09:4x, 사용자 요청 "어떻게 고쳐야 하는지 이해가 안 돼" → 직접 수정): `update_user_figures_20260919.py` — Fig. 1 기타 방법 열 Records excluded 663→665 · Reports sought 94→92 · Reports not retrieved 7→5(보조 검색의 확보 전 배제 2건을 선별 배제로 이동, 합산 규칙은 `make_fig1_prisma_v2.py`·`build_prisma_flow_md.py`), Fig. 6 ACTIVITY & OCCUPANCY → SOUNDSCAPE APPRAISAL 점선 화살표 + 'Reverse (appraisal)' 라벨. 백업 `01_논문작업/old/Figure_before_fig1_fig6_20260919.pptx`, PNG 는 PowerPoint COM 으로 그룹을 임시 슬라이드에 붙여 150 dpi 내보내기(`figures/user/`, 구본 `figures/user/old/`). 본문 3.1·4.3·4.6·Fig. 6 캡션 동기, 전문 확보 대상 283→281건. docx `20260919_ver1`.
