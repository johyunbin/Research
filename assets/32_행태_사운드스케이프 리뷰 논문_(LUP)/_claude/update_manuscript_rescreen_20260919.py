# -*- coding: utf-8 -*-
"""
Paper32 — 10% 재스크리닝 결과 반영 (2026-09-19, 최종 검토 D12)

자료(하드코딩 없음): 사용자가 채운 시트 + 원 판정 CSV + 전문 단계 최종 판정
  screening/rescreen10/rescreen10_sheet_KO_20260918_235400.xlsx   (Decision 열)
  screening/screening_results_20260802_221808.csv                 (원 제목·초록 판정)
  fulltext/corpus_v4_verdicts.csv                                 (최종 판정)
반영: 2.4 재스크리닝 절차 문장 · 3.1 결과 문장 · 2.9 "수행하지 않았다" 목록에서 재스크리닝 제외 · 4.6 한계 문장 · deviation_log
"""
import os, sys, csv, math, glob
from collections import Counter
from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
MS = os.path.join(BASE, "..", "01_논문작업", "Manuscript_KO.md")
SHEET = sorted(glob.glob(os.path.join(BASE, "screening", "rescreen10", "rescreen10_sheet_KO_*.xlsx")))[-1]
orig = {int(r["no"]): r["verdict"].strip() for r in csv.DictReader(
    open(os.path.join(BASE, "screening", "screening_results_20260802_221808.csv"), encoding="utf-8-sig"))}
final = {r["uid"]: r["final_verdict"] for r in csv.DictReader(
    open(os.path.join(BASE, "fulltext", "corpus_v4_verdicts.csv"), encoding="utf-8-sig"))}
pool = len(orig)

ws = load_workbook(SHEET, data_only=True)["Rescreen"]
head = [c.value for c in ws[1]]; ci = {n: head.index(n) for n in head}
rows = [(int(r[ci["Record ID"]]), str(r[ci["Decision"]] or "").strip().lower())
        for r in ws.iter_rows(min_row=2, values_only=True) if r[ci["Record ID"]] is not None]
assert all(d in ("include", "uncertain", "exclude") for _, d in rows), "판정이 빈 행이 있다"
n = len(rows)
ret = lambda v: "retain" if v in ("INCLUDE", "BORDERLINE", "include", "uncertain") else "exclude"
pairs = [(ret(orig[no]), ret(d)) for no, d in rows]
tab = Counter(pairs)
po = sum(a == b for a, b in pairs) / n
ca, cb = Counter(a for a, _ in pairs), Counter(b for _, b in pairs)
pe = sum(ca[l] * cb[l] for l in ("retain", "exclude")) / n ** 2
k = (po - pe) / (1 - pe)
se = math.sqrt(po * (1 - po) / (n * (1 - pe) ** 2))
lo, hi = k - 1.96 * se, min(1.0, k + 1.96 * se)
pabak = 2 * po - 1
dis = [no for (no, d), (a, b) in zip(rows, pairs) if a != b]
assert tab[("exclude", "retain")] == 0, "원 판정 배제 → 재판정 넘김 사례가 있다 — 문장을 다시 써야 한다"
fin = Counter(final.get(str(no), "NOT_RETRIEVED") for no in dis)
n_inc, n_exc = fin["FINAL_INCLUDE"], fin["FINAL_EXCLUDE"]
n_other = len(dis) - n_inc - n_exc
print(f"[일치도] n={n} po={po:.3f} kappa={k:.2f} [{lo:.2f},{hi:.2f}] PABAK={pabak:.2f} | 표 {dict(tab)} | 불일치 {len(dis)} → 최종 {dict(fin)}")

t = open(MS, encoding="utf-8").read()


def rep(a, b):
    global t
    if b in t:
        return
    assert t.count(a) == 1, (t.count(a), a[:60]); t = t.replace(a, b)


# 2.4 — 절차
rep("9월에 OpenAlex, Semantic Scholar, Europe PMC의 무료 원문과 추가로 구한 원문으로 다시 확보해 같은 기준으로 평가했다.",
    "9월에 OpenAlex, Semantic Scholar, Europe PMC의 무료 원문과 추가로 구한 원문으로 다시 확보해 같은 기준으로 평가했다. "
    f"제목·초록 선별의 재현성을 확인하기 위해, 등록한 대로 스크리닝 풀 {pool:,}건의 10%({n}건)를 무작위로 추출해 같은 리뷰어가 원 판정을 보지 않은 상태에서 "
    "다시 선별하고, 전문 검토로 넘길지 여부의 일치도를 Cohen의 κ와 유병률·편향 보정 κ(PABAK)로 산출했다.")

# 3.1 — 결과
other_txt = f", {n_other}건은 전문을 확보하지 못한 레코드였다" if n_other else ""
res = (f" 무작위로 추출한 {n}건의 재선별에서 전문 검토로 넘길지 여부의 일치율은 {po * 100:.1f}%였다(κ = {k:.2f}, 95% 신뢰구간 {lo:.2f}에서 {hi:.2f}, PABAK = {pabak:.2f}). "
       f"원 판정에서 배제한 {tab[('exclude', 'exclude')]}건은 재선별에서도 모두 배제됐고, 불일치 {len(dis)}건은 모두 원 판정이 전문 검토로 넘긴 레코드를 재선별에서 배제한 경우였다. "
       f"이 {len(dis)}건 가운데 {n_inc}건은 전문 평가에서 최종 포함됐고 {n_exc}건은 배제됐으며{other_txt}.")
if n_other == 0:
    res = res.replace("배제됐으며.", "배제됐다.")
rep(" 전문 단계에서 배제한 연구와 사유는 보충자료 S2에 정리했다.", " 전문 단계에서 배제한 연구와 사유는 보충자료 S2에 정리했다." + res)

# 2.9 — 편차 목록
rep("등록한 10% 표본 재스크리닝과 재추출, 효과 통계의 값별 원문 대조, 추출 파일럿(10편), 등록한 스크리닝 도구(Rayyan)의 사용은 수행하지 않았다.",
    "등록한 10% 표본 재스크리닝은 분석을 마친 뒤인 2026년 9월에 수행했고(2.4절, 3.1절), 등록한 10% 표본 재추출, 효과 통계의 값별 원문 대조, 추출 파일럿(10편), "
    "등록한 스크리닝 도구(Rayyan)의 사용은 수행하지 않았다.")

# 4.6 — 한계
rep("스크리닝과 추출은 한 명의 리뷰어가 수행했고(2.4절), 리뷰어 간 판정 일치도는 산출하지 못했다.",
    "스크리닝과 추출은 한 명의 리뷰어가 수행했고(2.4절), 재선별의 일치도(3.1절)는 같은 리뷰어의 판정이 시간이 지나도 유지되는지를 보여 줄 뿐 리뷰어 간 일치도를 대신하지 않는다.")
rep("등록한 재스크리닝과 재추출을 수행하지 않았으므로 선택 오류와 추출 오류의 가능성을 완전히 배제할 수 없다.",
    "재선별에서 원 판정이 배제한 레코드가 뒤집힌 사례는 없었으나, 등록한 재추출은 수행하지 않았으므로 추출 오류의 가능성을 완전히 배제할 수 없다.")
open(MS, "w", encoding="utf-8", newline="").write(t)

# deviation_log
p = os.path.join(BASE, "fulltext", "deviation_log.md"); d = open(p, encoding="utf-8").read()
mark = "### 2026-09-19 — 10% 재스크리닝 수행"
if mark not in d:
    d += (f"\n\n{mark}\n- 등록한 10% 재스크리닝을 분석 종료 후에 수행(평가자 내 일치, 원 판정 블라인드, 시드 20260917, {n}/{pool:,}건). "
          f"넘김 vs 배제 일치율 {po * 100:.1f}% · κ {k:.2f} [{lo:.2f}, {hi:.2f}] · PABAK {pabak:.2f}. 불일치 {len(dis)}건은 전부 원 판정 넘김 → 재판정 배제"
          f"(최종 포함 {n_inc}·배제 {n_exc}·미확보 {n_other}). 배제 코드는 재판정에서 기록하지 않음. 결과 파일 `screening/rescreen10/rescreen10_agreement_*.md`. "
          "9/18 OSF 갱신본은 '미수행'으로 적혀 있으므로 다음 OSF 갱신 때 정정 대상.\n")
    open(p, "w", encoding="utf-8", newline="").write(d)
print("[완료] 2.4 · 3.1 · 2.9 · 4.6 · deviation_log")
