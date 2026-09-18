# 과제: paper32 원고 수치의 독립 재검증 (read-only — 파일을 수정하지 마라)
작업 디렉터리(macmini): /Users/hyunbin/Research/assets/32_행태_사운드스케이프 리뷰 논문_(LUP)
원고: 01_논문작업/Manuscript_KO.md (한국어). 분석 규칙: _claude/fulltext/analysis_rules.md. 편차 기록: _claude/fulltext/deviation_log.md.

## 1. 메타분석 재계산 (주검증)
- 입력(원 추출값): _claude/fulltext/effect_sizes_all.csv, _claude/fulltext/ma/ma_update_effects.csv. 대조용 입력표: _claude/fulltext/ma/ma_walking_input.csv, ma_staying_input.csv, ma_social_input.csv, ma_correlation_input.csv. 정본 결과: _claude/fulltext/ma/ma_forest_data.json, ma_v2_raw.json, ma_sensitivity_v2_raw.json. 기존 구현: _claude/ma_v2.py, ma_sensitivity_v2.py (참고만 하고 재계산은 독립 코드로).
- 네 클러스터(MA1 보행속도 k=3, MA2 체류 k=3, MA3 사회적 상호작용 k=4, MA4 소리–행태 상관 k=7)에 대해 효과크기 변환(Hedges g 소표본 보정, 2×2 OR→d Chinn 변환 d=ln(OR)·√3/π, Fisher z)부터 REML τ², Hartung–Knapp 신뢰구간, 95% 예측구간, Q 기반 I², p 값까지 독립 구현(Python, numpy/scipy)으로 재계산하라. 논문 내 다중 효과는 규칙 §3(ρ=0.5 합성)을 따르라.
- 원고 Table 2(연구별 효과·CI), Table 3(합성값·민감도 행 전부: LOO, low 제외, 관측 n, ρ 제외, 복원 입력 제외, 481 포함, 665/532 제외, 인용추적 제외, CT0175 포함, CT0414 포함, 917 포함, 709·CT0171·1305/713 추가), 3.4·3.5절 본문, 초록, 결론의 모든 수치와 대조하라.
- 판정 기준: 원고 표기 자릿수에서 일치 = "일치"; 반올림 경계(원값 소수 4자리를 병기) = "경계"; 그 외 = "불일치"(원인 추정 첨부).

## 2. 집계 재현
- Table 1(설계·세팅·국가·시기·방향·측정 세대·MMAT)을 _claude/fulltext/table1_v2.csv, corpus_v4_extraction.csv, corpus_v4_verdicts.csv, quality_v2.csv 에서 재현. 부록 B(Table B1) 113행과 Table 1 합계 일치 여부.
- _claude/figures/fig_data.json 의 PRISMA 수치(DB 189/6/183/86/6/91, CT 79/5/74/54/2/18, OAS 15/2/0/13/8/1/4, 포함 113·민감도 9)를 _claude/fulltext/retrieval_status_all.csv·ft_exclusion_reasons.csv·corpus_v4_verdicts.csv 로 재현하고 원고 3.1·Fig. 1 캡션·4.6 과 대조.
- 3.2·3.3·3.6·3.7 의 수치(2020년 이후 80편·중앙값 2022·참가자 중앙값 130(IQR 30–408)·국가 China 48 등·MMAT 25/45/43·방향 120/88/40·G1 66·G2 49·G3 31·병용 30)를 재현.

## 3. 인용 번호 무결성
본문 [N] 토큰이 1..55 를 빠짐없이·초과 없이 쓰는지, 첫 등장 순인지, 참고문헌 55건과 대응하는지.

## 4. 검증 도구 결함 보완안
_claude/verify_manuscript.py 는 "산출값이 원고 어딘가에 있는가"만 검사해 참고문헌 쪽수 등과 우연히 일치해도 통과한다. 절·문장 맥락(예: 특정 절 안의 "N편" 패턴)을 요구하는 검사로 바꾸는 패치를 diff 형태로 제안하라(적용은 하지 마라).

## 출력(한글 markdown)
- §1 클러스터별 재계산 대조표(항목 · 원고값 · 재계산값 · 판정) — 주분석 4개 + 민감도 행 전부
- §2 집계 재현 대조표 · §3 인용 무결성 결과 · §4 패치 diff
- 마지막에 "불일치·경계 항목 요약"과 실행한 코드 경로/명령을 적어라.


반드시 한글로 답하라. 코드·식별자·파일 경로·영문 용어는 원문 그대로 둔다. 확실하지 않은 것은 '확인 불가'라고 적고 추측으로 채우지 마라.
