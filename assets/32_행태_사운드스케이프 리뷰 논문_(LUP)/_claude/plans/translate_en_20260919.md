# paper32 — 영문 번역 실행 로그 (2026-09-19)

승인 계획: `~/.claude/plans/inherited-swinging-moler.md` (ExitPlanMode 승인 13:1x KST). 기준 정본 `01_논문작업/Manuscript_KO.md`.

## 결과

- `01_논문작업/Manuscript_EN.md` (정본에서 기계적으로 파생: 번역 단위 74개 + 그대로 옮긴 표·캡션·참고문헌·부록) → `Manuscript_EN_20260919_ver0.docx` (문단 366 · 표 6 · 절제목 42 · 그림 6 = 한글 빌드와 동일)
- 기계 대조 `verify_en_sync.py`: 단위별 숫자 다중집합·인용 토큰·통계 기호·그림/표 참조 불일치 0 · 한글 0 · 긴 대시 0 · 금지 표현 0 · AI 언급은 2.4 한 문장과 선언부뿐
- 분량: 전체 21,933단어(초록 510) — 한도 10,000 · 절감 후보 `translation/reduction_candidates_20260919.md`

## 단계 기록

1. 준비 — `translation/split_units.py`(74단위·6배치, KO sha256 기록) · `translation/style_pack.md`(규칙 12 · 금지 문체 · 고정 용어 40여 항목) · 표현 뱅크 갱신(제목, study–domain pair, 재선별 용어, §3 낡은 수치 경고).
2. 번역 — Opus 서브에이전트 6배치 병렬. ⚠️ 전원 꺼짐으로 ExitPlanMode 승인이 끊긴 상태에서 띄운 탓에 배치 1·2·5 는 계획 모드에 걸려 파일을 못 쓰고 `~/.claude/plans/inherited-swinging-moler-agent-*.md` 에 결과를 남김 → 승인 후 그 JSON 을 `en_part_k.json` 으로 옮김(3·4·6 은 직접 기록).
3. 조립 — `translation/assemble_en.py`(KO 해시 확인 · 보정은 `en_overrides.json` 에만 누적).
4. 기계 대조 1차 — 문제 4건: 초록 통계 기호 기울임(KO 에 없음 → 제거), "1차 선별" 숫자(검증기 보정), AI 문장 위치 오탐(검증기 보정), **Table 3 "low-quality studies"**(정본 표 자체의 표현 — 표현 뱅크 금지어 → 생성기·정본·영문 모두 "studies rated low on the MMAT").
5. 검토
   - 한↔영 역검토(fresh Opus, 전 단위 + 16개 절 문장 단위): 6건(A 1 · B 5). 반영 5 — U0212 인용 추적 3편 제외 사유 뭉침(A), U0214 오즈비 변환 주체, U0256 음수 추정치 "커졌다" → magnitude, U0353 confirmed → found, U0391 walking pleasantness → walking comfort(Table 2 와 통일). 미반영 1 — U0409 "responsibly"(한글에 없으나 표현 뱅크 §5 확정 문장이라 유지).
   - 문체·일관성 검토(Opus 통독): 43건 전부 반영(fluency 31 · tense 5 · terminology 3 · spelling 2 · person 2). 용어 통일: citation searching / supplementary index / study–domain pair / sought again / preregistered. 단독 저자 원고의 "we" 2곳 제거.
   - ChatGPT(broker, 웹 CDP · 모델 표기 확인 불가로 degraded → 참고 의견): 40건 중 32건 반영, 7건은 앞선 수정과 겹쳐 대상 없음, 1건(U0385 "Measurement generations appear cumulative rather than substitutive." = 표현 뱅크 문장) 제외. 총평: 수정 후 원어민 연구자가 다듬은 수준, 남은 번역투는 evidence/corpus/framework 주어 반복과 추상명사 연쇄.
   - 적용 기록 `translation/edits_log.md` · 검토 원본 `review_backcheck.json`·`review_style.json`·`review_chatgpt.json`(+raw).
6. **정본(KO) 수치 정정 2건** — 문체 검토자가 본문↔표 불일치를 발견, 원값 확인 후 KO·EN 동시 정정: 3.5 Franěk 2019 *g* −0.63 → **−0.62**(연구 내 합성 −0.6195, 9/18 군당 n 정정 때 본문만 구값으로 남음) · 3.6 배경음악 연구 포함 *p* 0.145 → **0.146**(원값 0.14634). 표는 생성본이라 원래 맞았다. 한글 빌드 `Manuscript_KO_20260919_ver3.docx`.
   - 교훈: `verify_manuscript.py` 는 합성값만 대조하고 연구별 효과·민감도 p 값의 본문 인용은 대조하지 않는다 → 다음에 본문 수치를 고칠 때 Table 2·3 셀과의 대조를 추가할 것.

## 번역자가 보고한 모호 문장(의미 확인용 — 현재 처리 방식)

| 단위 | 한글 | 처리 |
|---|---|---|
| U0029 초록 | "현장 관찰" | G2 = systematic observation (3.2 설계 범주 field observation 과 구분) |
| U0097 2.3 | "84편의 참고문헌과 피인용 문헌" | 84편 연구의 참고문헌(후방 413)·피인용 문헌(전방 1,660) |
| U0113 2.7 | "저자가 유의하다고 보고했거나 효과 방향이 분명한 기술 통계만" | 두 갈래 병렬(유의 보고 결과 / 방향이 분명한 기술 통계) |
| U0125 2.9 | "이 지연은 포함 연구(4편)와 메타분석 기여(0편)를 바꾸지 않았다" | 이 경로의 포함 연구 수(4)와 메타분석 기여 수(0)가 바뀌지 않았다 |
| U0260 3.6 | "측정점 평균 군중밀도를 응답자 수로 분석한 연구" | 응답자 수를 표본 크기로 분석 |
| U0377 4.4 | "40명 중 20명에서 5명으로 줄었고" | from 20 of 40 to 5 (분모 40 공통) |
| U0391 4.6 | "원 판정이 배제한 레코드가 뒤집힌 사례는 없었으나" | 원 선별에서 배제된 레코드가 재선별에서 포함으로 바뀐 사례 없음 |
| U0397 4.7 | "보행 현장실험이 먼저 필요하다 … 그러한 실험 한 편만으로도" | 첫 문장 복수, 둘째 문장 "A single such experiment" |
| U0407 5 | "음향 측정 결과로 좁혀도 12%였다" | 분모 208 유지 |

## 다음 단계(범위 밖 — 사용자 결정 후)

분량 절감(먼저 정할 것: 포함 연구 80건 서지의 위치 · 부록의 보충자료 이동 · 목표 단어 수) → APA 저자–연도 변환과 포함 문헌 * 표시 → 하이라이트·키워드·커버레터 → 익명화 판본 → S4 PRISMA 체크리스트 → OSF 재갱신(10% 재선별 수행 사실 반영).
