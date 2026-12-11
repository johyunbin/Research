# JASA 투고 체크리스트 — 예악당 생리반응

> 폴더: `260618_1차투고_JASA` · 작성 2026-06-18 · 타깃: **The Journal of the Acoustical Society of America** (ASA/AIP, SCI-E, IF 2.1, Q1 ACOUSTICS, 한양 질적보정 6)
> ★ 지도교수님 방침: **JASA 먼저 → (불발 시) Scientific Reports**(SciRep 패키지는 `260628_1차투고_SciRep`에 준비됨)

## 1. 제출 파일 (이 폴더)
- [x] `01_Cover_Letter.docx` — JASA 편집장 대상(실내·심리/생리음향 scope·soundness)
- [ ] `00_Key_Points.docx` — 내부용(JASA Highlights 미사용). **현재 폴더에 없음**(제출 불필요) · 필요 시 SciRep 폴더 동일본/재생성
- [x] `02_Manuscript.docx` — **APAC 원본 full-length**(압축 없음) + 통계 개선(Option A) + JASA 템플릿. 본문에 **Fig 1–8 + Table I + Appendix A·B** 포함
- [x] `Figure 1–8.jpg` — 본문 임베드(**Fig 8 = EEG ROI 본문 복귀**) · 개정 시 별도 파일 업로드
- [x] `2023-10 JASA Word Template.dotx` — 적용한 공식 템플릿(참고)
- (제거됨) `03_Supplementary_Information.docx` — 부록(Appendix A·B)으로 대체. SciRep 폴더엔 유지

## 2. 공식 JASA 템플릿 적용 (`2023-10 JASA Word Template.dotx`)
- 템플릿을 직접 열어 **JASA 전용 스타일** 적용: Title · JASA Authors · JASA Affiliations · JASA Abstract · JASA FIRST-LEVEL HEADING(I–V) · JASA second-level heading(A,B,… **섹션마다 A로 재시작**) · JASA Body Text · JASA Equations · JASA Figure Captions and Endnotes · JASA UN-NUMBERED HEADINGS / un-numbered subheadings
- 구조(APAC 원본 유지): I. Introduction → II. Methods → III. Results → IV. Discussion → V. Conclusions → ACKNOWLEDGMENTS → AUTHOR DECLARATIONS(Conflict of Interest · Author Contributions · Ethics Approval) → DATA AVAILABILITY → **APPENDIX A · APPENDIX B**(논문 내 부록) → REFERENCES
- 참고문헌: **JASA 번호식**(이니셜·제목 따옴표·"and"·vol·(year)), 본문 superscript 인용·인용순 자동 재번호(53개)
- 초록 **197단어**(≤200·인칭대명사·"new/novel" 없음) · 본문 full-length(~8,840단어, 압축 없음) + 통계 개선(Option A)
- **그림 8개 본문 임베드 + 캡션**(Fig 8=EEG ROI 포함, "FIG. N. (Color online).") · **Table I 본문** · **Appendix A·B 논문 내 부록**(B.1·B.2 표에 **BH-FDR q값 열** 추가 = 통계 보완) · 수식 JASA Equations 스타일
- keywords·PACS는 **본문 미포함**(템플릿에 칸 없음 → 투고 시스템 입력)

## 3. 투고 시스템(Editorial Manager) 입력값
| 항목 | 값 |
|---|---|
| Article type | Regular research article |
| Technical area | Architectural Acoustics (또는 Psychological and Physiological Acoustics) |
| Title | Listener preferences and psychophysiological responses to acoustic conditions in a music performance space |
| Abstract | 02_Manuscript 초록 (**197단어**, ≤200 ✓) |
| Keywords | room acoustics; music performance space; auralization; listener preference; HRV; EEG |
| **PACS** | 템플릿 본문엔 칸 없음 → 투고 시스템에서 요청 시 입력. 제안: 43.55.−n, 43.55.Hy, 43.66.−x, 43.75.−z (Sec. 43에서 확정) |
| Corresponding author | Hyun In Jo · best2012@hanyang.ac.kr · +82 2 2220 1795 |

## 4. 필수 statement (본문 포함 ✓)
- [x] Conflict of interest — "no conflicts to disclose" (JASA 문구)
- [x] Author contributions — CRediT
- [x] Data availability — 요청 시 제공 + 윤리적 사유(JASA는 regular article에 필수)
- [x] Acknowledgments + Funding (KHIDI HI22C197300)
- [x] Ethics — IRB HYUIRB-202211-004 (Methods) + informed consent

## 5. 투고 전 최종 점검 (직접)
- [x] **초록 한도 확정**: regular article **200단어** (확인 완료) → 초록 **197단어**로 트림 완료.
- [x] **상·하첨자 정정**(원본 대조): 참조 번호 **윗첨자** ✓ · C₈₀·T₃₀·IACC_E3·NN_i **아래첨자**(본문·표·초록·캡션 일관) ✓ · ms²·μV²·10⁻⁵ 유니코드 보존 ✓ · 저자/소속/인용 윗첨자 ✓
- [x] **Cover Letter**: 편집장 **James F. Lynch**(현 JASA EiC 확인 ✓) · 날짜 2026-06-19 ✓ · scope/soundness 프레이밍 적절
- [ ] ⚠️ **수식 (1)(2)**: 현재 JASA Equations 스타일 **텍스트**로 입력됨. **AIP는 편집 가능한 수식 필수** → Word 수식편집기로 재입력(아래 LaTeX):
  - `SDNN=\sqrt{\frac{1}{N-1}\sum_{i=1}^{N}\left(NN_i-\overline{NN}\right)^2}`
  - `RMSSD=\sqrt{\frac{1}{N-1}\sum_{i=1}^{N-1}\left(NN_{i+1}-NN_i\right)^2}`
- [x] 그림: 본문 임베드 완료 / 해상도 Fig 1–7 1단(88mm) ≥300dpi · **Fig 6은 2단 시 174dpi → 1단 권장** · 라인아트 600dpi · 개정 시 별도 파일 업로드
- [ ] 영문 교열 · ORCID 등록 · 공저자 정보
- [ ] 추천 심사위원(아래) 이해상충 확인 · Cover Letter 날짜
- [ ] page charge: >12 published pages면 부과(현재 분량상 가능성 有 — 확인)
- [ ] (선택) LaTeX 템플릿 제출 시 ASA 공식 LaTeX 패키지 사용

## 6. 추천/기피 심사위원 (이해상충 직접 확인)
- 후보(공저·최근협업·동일기관 아닌지 확인): Tapio Lokki(Aalto), Densil Cabrera(Univ. Sydney), Cheol-Ho Jeong(DTU), Francesco Aletta(UCL)
- 기피 권고: Jian Kang(Applied Acoustics EiC — 본 연구 데스크리젝)

## 7. 통계 처리 방침 (합의 — Option A, JASA에서 특히 중요)
- 1차 지표 사전지정 = LF, 피로지수(두 분석 모두 유의 = 수렴증거)
- HRV 21지표 비독립성 → 일괄 보정 과보수적 / **BH-FDR = Supplementary Table S4**(단일지표 미생존 투명 보고: between-cond 최소 q=0.137, rmcorr 최소 q=0.126)
- 2차 지표 = exploratory · 근거 Laborde et al. (2017)
