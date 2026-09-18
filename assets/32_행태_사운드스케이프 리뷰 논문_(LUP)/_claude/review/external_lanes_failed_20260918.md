# 외부 모델 레인 실패 기록 (2026-09-18 최종 검토 2b)

| 레인 | 요청 id | 결과 | 원인(브로커 기록) | 대체 |
|---|---|---|---|---|
| Codex | 20260918-211434-hyunbin-review-2 | failed | primary·fallback 모두 한도 락(09-19 01:59 KST 해제, exit 3) | Claude 서브에이전트 수치 재검증 → `numeric_check_20260918.md` |
| ChatGPT | 20260918-211433 / 20260918-212054 | manual_required ×2 | web CDP: captcha(우회 금지) · desktop: 컴포저 선점(force 미사용) | Claude 서브에이전트 편집자 판정 → `external_substitute_editor_20260918.md` |
| Gemini | 20260918-211434 / 20260918-212320 | 65자·523자 무내용 회신 | 72k자 인라인 프롬프트 깨짐 · 첨부 파일 미전달(web lane) | Claude 서브에이전트 정합성 전수 → `external_substitute_consistency_20260918.md` |

교차 모델 검증은 이번 라운드에 성립하지 않았다. 번역 후 영문본 검토 때 macmini 라이브 세션(`/chatgpt`·`/gemini`)에서 재시도한다.
