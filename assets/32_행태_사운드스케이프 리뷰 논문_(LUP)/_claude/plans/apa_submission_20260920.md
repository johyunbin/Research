# paper32 — APA 변환과 투고 패키지 (2026-09-20)

사용자 지시: 투고 폴더 `01_논문작업/260921_LUP_투고/` 에 ① 하이라이트·커버레터 작성(폴더의 예시 파일 서식) ② Fig 2–5 저장
③ APA 변환(국문·영문 모두). 사용자가 직접 만든 것: 02_Title Page · 03_Abstract · 04_Manuscript(익명) · 05_Supplementary · Fig 1·6.

## 1. APA 7 변환

- 정본이 바뀌었다: `Manuscript_KO.md` 와 `translation/en_part_1.json` 의 인용이 이제 저자–연도다. 번호식 판은
  `01_논문작업/old/Manuscript_{KO,EN}_numbered_20260920.md` · `_claude/apa/numbered_backup/` 에 보관.
- 절차(재현): `apa/build_apa_refs.py`(Crossref 86건 + 직접 표기 6건, 번호식 서지와 저자·연도·권 교차 확인)
  → `apa/convert_to_apa.py`(본문 인용·참고문헌 교체, 기록 `apa/conversion_log.md`) → `translation/split_units.py` → `assemble_en.py`
  → `verify_en_sync.py`(단위별 숫자 + **저자 성 다중집합** 대조로 바꿈) → `build_docx.py`.
  ★ `convert_to_apa.py` 는 번호식 보관본에서 정본을 다시 만든다 — 변환 뒤에 정본을 손봤으면 `--force` 없이는 멈춘다(`.converted_sha`).
  이후의 본문 수정은 APA 정본에 직접(`rewrite/apply_paired_edits.py`). `insert_citations.py`·`reduce/renumber_both.py` 는 번호식 전용이라 이제 쓰지 않는다.
- 규칙: 1인 Family · 2인 "A & B"(서술형 and / 한글 과·와) · 3인 이상 et al.(한글 서술형 "등") · 한 괄호 안은 참고문헌 목록 순서 ·
  같은 라벨·같은 해인데 저자 구성이 다르면 이름을 늘려 적는다(APA 7 §8.18):
  `Aletta, Kang, & Axelsson (2016)` / `Aletta, Lepore, et al. (2016)` · `Zhang, Ma, et al. (2025a, 2025b)` / `Zhang, Song, et al. (2025)`.
  Table 2 와 Fig. 4(숲 그림) 의 Aletta 표기도 같게 바꿨다(`make_figures.py` FOREST_LABEL → `build_ma_char_table.py`).
  첫 저자 성이 같고 머리글자가 다른 경우의 머리글자 표기(§8.20)는 적용하지 않았다(Chen X./Chen Y. 등 — 학술지 관행).
- 서술형 18곳(한·영 동일), 괄호형 73곳. 영문 U0180 은 괄호가 맞붙어 "only when Moser (1988) was left out (…)" 로 고쳤다.
- 참고문헌 97건(번호식 92건 + Table 2 에만 나오던 메타분석 기여 연구 5건 — 5절 참조): 알파벳순 · 논문번호는 "Article N" · 제목은 문장형 대소문자(Title Case 로 등록된 35건을 손으로 확인해 바꿈) ·
  부제 첫 글자 대문자 · 호·쪽 범위는 반각 줄표 · BMJ 3건의 권 보정 · Frontiers 2014 논문번호 보정 · Cities & Health 는 Advance online publication.
- **포함 연구 별표**: 97건 중 65건(보충자료의 113편 목록과 DOI·제목 대조). 목록 머리에 안내문
  "References marked with an asterisk indicate studies included in the review. The full list … Supplementary Table S2."
- 단어 수(영문): 본문+표+참고문헌 약 11,260(초록 259 별도) — 저자–연도 인용, APA 서지, 추가 서지 5건으로 약 560단어 늘었다.
- 보충자료 서지 [S1]–[S113] 도 APA 7 로: `apa/supp_refs_to_apa.py`(본문 목록과 겹치는 65건은 같은 문자열, 나머지 48건은 Crossref + 교차 확인,
  제목 29건 문장형 `apa/supp_title_case.json`, 레코드가 불완전한 2건은 직접 표기) → `apa/apply_supp_refs.py`(사용자 서식본 docx 에 글자만 교체,
  [S1] 이 제목 서식(굵게)을 물려받은 것을 [S2] 서식으로 맞춤). 바꾸기 전 파일 = `old/Supplementary_material_numbered_20260920.docx`.

## 2. 빌드·투고 폴더

- `build_docx.py` 에 `--anonymous`(서론~참고문헌만, 표지·초록·선언부 제외 = 사용자가 만든 04 파일의 구성) · `--out <경로>` 추가,
  참고문헌 안내문은 내어쓰기 없는 문단.
- `tidy_top_blanks.ps1`(Word COM): 쪽 맨 위에 걸린 빈 문단 삭제 + 쪽 끝에 걸린 제목(y > 670 pt)을 새 쪽으로 — 사용자가 첫 04 파일에서 손으로 하던 정리.
  이번 판: 3.5 앞 빈 줄 삭제, 3.3·3.4 제목을 새 쪽으로.
- 투고 폴더: `04_Manuscript_without author details.docx`(파일명의 with → without 바로잡음, 사용자의 번호식 04 는 `old/04_Manuscript_numbered_user_20260920.docx`) ·
  `05_Supplementary_material.docx`(APA 서지) · `Figure/Fig 2–5.png`(`export_submission_figures.py`, 벡터 PDF → 600 dpi) ·
  `00_Cover_Letter.docx`·`01_Highlights.docx`(`make_submission_letters.py`, 예시 원본은 `_claude/submission/format_examples/`).
- 빌드: `Manuscript_KO_20260920_ver8.docx` · `Manuscript_EN_20260920_ver6.docx`. Word 실측: Table 1–4 모두 한 쪽.

## 3. 검증

- 기계: `verify_en_sync.py` 문제 0 · `verify_manuscript.py` 일치 · `verify_consistency_v2.py` 전 항목 일치 · 변환 재실행 결정적(바이트 동일).
- 독립 검토: 아래 "검토 결과" 참조.

## 4. 사용자에게 알린 것

- 04 익명 원고에 OSF 등록 주소(osf.io/7ew8q)가 그대로 있다 — 이중 익명 심사에서 저자를 드러낼 수 있어 익명 열람 링크나 가림 처리를 권함(사용자 결정).
- Title Page·선언부의 Ethics 문장이 2차 자료 분석용 문구다(체계적 문헌고찰에 맞는 문장 제안).

## 5. 검토 결과와 반영 (2026-09-20 06:20–06:50)

- **Codex(broker)**: 한도 락(exit 3, 11:22 KST 해제) — 생략. **Gemini(broker, 웹 CDP)**: 사고수준 미적용(degraded)으로 응답.
  채택 = ① Crossref 가 스페인어 복합 성을 잘못 나눈 `Morillas, J. M. B.` → `Barrigón Morillas, J. M.`(같은 저자의 다른 서지와 일치, 본문 인용·정렬·보충자료까지 반영)
  ② JRSS-A 의 게재 당시 공식 명칭. 기각 = Buildings 16(10) "미래 호수"(반월간지라 정상) · Beeco 2011 DOI(없음) · 생략 부호 표기.
- **독립 검토 A(본문 인용·참고문헌, fresh 서브에이전트)**: 채택 = A1 **Table 2 에만 나오던 메타분석 기여 연구 5편을 참고문헌에 추가**(92 → 97건, 별표 65) ·
  A2 이름을 늘려 적은 서술형 인용 앞뒤를 쌍반점으로(EN U0043) · B1 안내문 "indicate" · B2 같은 보행자 자료 두 편을 모두 인용(deviation_log 의 CT0126 ↔ CT0322 로 확인) ·
  B3 a/b 는 머리 관사를 빼고 제목순(메타분석 = 2025a, 맥락 틀 = 2025b) · B5 한글 "Aletta, Kang과 Axelsson(2016)" · B6 한글 인용 위치(U0109) ·
  B8 byline 표기(Miedema H. M. E.·Oudshoorn C. G. M.·Rücker·Brown A. L.). 미채택 = 표 안의 "&"(관행) · 한글 연결어미 뒤 쉼표(기존 문체).
  확인된 것 = 번호식 잔존 0 · 목록 ↔ 본문 1:1 · 괄호 안 순서 · 한글 조사 · 한·영 40개 단위의 인용 방식 일치 · 인용 외 글자 변경 없음.
- **독립 검토 B(커버레터·하이라이트)**: 수치·주장 전부 원고와 일치, "조건 대비 클러스터" 한정 유지 확인. 채택 = 하이라이트 4 에 "or soundscape" ·
  하이라이트 5 축약(85자 경계) · 하이라이트 3 "differed from zero" · 커버레터의 Aletta·Zhang 표기. 유지 = "Dear Editors:"(사용자 예시) · 하이라이트 2(초록과 같은 표현).
- 보충자료: 서지를 APA 순서로 다시 번호 매김(67건 번호 변경, Table S2 의 Ref. 열 동기화·행 ↔ 서지 전수 대조 일치), Barrigón Morillas 행을 B 자리로,
  표기 연도가 서지와 달랐던 세 연구(Fang 2023→2024 · Kuldna 2019→2020 · Yang 2021→2022)를 서지에 맞춤.
- 최종 기계 검증: verify_en_sync 문제 0 · verify_manuscript 일치 · verify_consistency_v2 전 항목 일치 · Word 실측 KO ver8·EN ver6·익명 원고 모두 Table 1–4 한 쪽.

## 6. 사용자 결정 반영 (2026-09-20 오전)

- 익명 원고의 OSF 등록 주소 → "registration link blinded for review"(`build_docx.py` `BLIND`, `--anonymous` 에서만). 심사자용 파일의 문서 속성 작성자·수정자 비움(`finalize_submission_folder.py`).
- Ethics 문장을 문헌고찰용 문구로(정본 선언부·Title Page).
- 사용자가 04 원고에서 줄인 Fig. 5 폭 137.3 mm 를 빌더에 반영(`USER_FIG_W`).
- **참고문헌의 포함 연구 별표와 목록 머리 안내문 제거**(`MARK_INCLUDED = False`). LUP Guide §2.3 은 APA 6판 §6.26 방식을 요구하지만 사용자가 준 LUP 리뷰 예시 4편은 모두 쓰지 않는다 —
  사용자 판단 "일반적인 표현이 아니다". 포함 연구 전체 목록은 보충자료 Table S2(본문 3.2절이 가리킨다). 1·5절의 별표 서술은 그 시점의 기록이다.
- 빌드 `Manuscript_KO_20260920_ver10.docx`·`Manuscript_EN_20260920_ver8.docx`, 익명 원고 42쪽, Word 실측 Table 1–4 모두 한 쪽.
