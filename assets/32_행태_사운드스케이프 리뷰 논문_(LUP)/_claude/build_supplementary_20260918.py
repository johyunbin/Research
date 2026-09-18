# -*- coding: utf-8 -*-
"""
Paper32 — 보충자료 S1–S3 생성 (최종 검토 D-P, 2026-09-18) + 원고 참조 문장 3곳

  S1  효과크기 산출·변환·복원 경로표 — fulltext/ma/ma_{walking,staying,social,correlation}_input.csv + ma_update_effects.csv
  S2  전문 단계 배제 연구 목록과 사유 — fulltext/ft_exclusion_reasons.csv (+ 제목: corpus_v4_verdicts.csv)
  S3  포함 연구별 MMAT 2018 문항 판정표 — fulltext/quality_v2.csv (FINAL_INCLUDE 113편) + table1_v2.csv 라벨
  S4  PRISMA 2020·PRISMA-S 체크리스트 — 영문 확정 후(쪽 기재) 별도
출력: 01_논문작업/supplementary/Supplementary_S1-S3_<타임코드>.xlsx + README
"""
import os, csv, sys, json, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
FT = os.path.join(BASE, "fulltext")
OUT = os.path.join(BASE, "..", "01_논문작업", "supplementary")
os.makedirs(OUT, exist_ok=True)
MS = os.path.join(BASE, "..", "01_논문작업", "Manuscript_KO.md")


def rd(p):
    return list(csv.DictReader(open(p, encoding="utf-8-sig")))


def sheet(wb, title, header, rows, widths):
    ws = wb.create_sheet(title)
    ws.append(header)
    for c in ws[1]:
        c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7"); c.alignment = Alignment(wrap_text=True, vertical="top")
    for r in rows:
        ws.append(r)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
    return ws


t1 = {r["uid"]: r for r in rd(os.path.join(FT, "table1_v2.csv")) if r["verdict"] == "FINAL_INCLUDE"}
look = json.load(open(os.path.join(FT, "appendix_b_author_lookup.json"), encoding="utf-8"))


def label(uid):
    r = t1.get(uid)
    if not r:
        return ""
    s = r["study"]
    if s.startswith("[") and look.get(uid, {}).get("label"):
        s = f"{look[uid]['label']} ({r['year']})"
    return s


wb = Workbook(); wb.remove(wb.active)

# ── S1 ──
s1 = []
CL = {"walking": ("Walking speed (MA1)", "Hedges g"), "staying": ("Staying (MA2)", "Hedges g"),
      "social": ("Social interaction (MA3)", "Hedges g"), "correlation": ("Sound–behaviour correlation (MA4)", "r")}
for key, (cl, es) in CL.items():
    for r in rd(os.path.join(FT, "ma", f"ma_{key}_input.csv")):
        if key == "walking":
            s1.append([cl, r["no"], label(r["no"]) or r["label"], es, r["g"], r["var"], r.get("contrast", ""),
                       f"m/sd/n: {r['m_pos']}/{r['sd_pos']}/{r['n_pos']} vs {r['m_neg']}/{r['sd_neg']}/{r['n_neg']}", r["source"], r["note"], "main"])
        elif key == "correlation":
            s1.append([cl, r["no"], label(r["no"]) or r["label"], es, r["r"], r.get("v_override", ""), "", f"n = {r['n']}", r["src"], r.get("reason", ""), r["status"]])
        else:
            s1.append([cl, r["no"], label(r["no"]) or r["label"], es, r["g"], r["v"], "", "", r["source"], r["note"], "main"])
ws = sheet(wb, "S1_effect_inputs", ["Cluster", "UID", "Study", "Effect metric", "Estimate", "Variance (or override)", "Contrast", "Raw values", "Source in paper", "Conversion / imputation note", "Status"],
           s1, [26, 8, 30, 10, 10, 12, 26, 34, 28, 48, 10])
upd = rd(os.path.join(FT, "ma", "ma_update_effects.csv"))
sheet(wb, "S1b_september_updates", ["UID", "Cluster", "Decision", "Variant", "Study", "Source", "Values verbatim", "n info", "Method", "y", "v", "r", "lo95", "hi95", "Reason"],
      [[r["uid"], r["cluster"], r["decision"], r["variant"], label(r["uid"]) or r["label"], r["source"], r["values_verbatim"], r["n_info"], r["method"], r["y"], r["v"], r["r"], r["lo95"], r["hi95"], r["reason"]] for r in upd],
      [8, 14, 12, 12, 28, 22, 40, 16, 22, 9, 9, 9, 9, 9, 40])

# ── S2 ──
# 제목·연도: 경로별 선별·확보 기록에서 모은다(uid 열 이름이 no/uid 로 다르다)
meta = {}
# CT/OAS 배제 uid(CT0010·OAS0125)는 선별표의 rec/sid(원 번호)와 corpus_v4_verdicts.csv orig_id 로 이어진다
orig = {}
for r in rd(os.path.join(FT, "corpus_v4_verdicts.csv")):
    pre = {"citation-tracking": "CT", "openalex-supplementary": "OAS"}.get(r["source"])
    if pre:
        orig[(pre, r["orig_id"].strip())] = r["uid"]
for fn in ("fulltext_status_20260803.csv", "ft_verdicts_v2.csv", "db_oa_retrieval_20260917_233746.csv", "ct_screen_final.csv", "oa_supp_screen_final.csv"):
    fp = os.path.join(FT, fn)
    if not os.path.exists(fp):
        continue
    for r in rd(fp):
        u = (r.get("uid") or r.get("no") or "").strip()
        if not u and r.get("rec"):
            u = orig.get(("CT", r["rec"].strip()), "")
        if not u and r.get("sid"):
            u = orig.get(("OAS", r["sid"].strip()), "")
        if u and r.get("title") and u not in meta:
            meta[u] = {"title": r.get("title", ""), "year": r.get("year", "")}
exc = rd(os.path.join(FT, "ft_exclusion_reasons.csv"))
BR = {"DB": "Database search", "CT": "Citation searching", "OAS": "Supplementary index (OpenAlex)"}
rows2 = [[r["uid"], BR.get(r["branch"], r["branch"]), meta.get(r["uid"], {}).get("year", ""),
          meta.get(r["uid"], {}).get("title", ""), r["reason_code"], r["category"], r["basis"]] for r in exc]
print("[S2] 제목 확보", sum(1 for x in rows2 if x[3]), "/", len(rows2))
rows2.sort(key=lambda x: (x[1], x[4], str(x[0])))
sheet(wb, "S2_fulltext_exclusions", ["UID", "Route", "Year", "Title", "Reason code", "Exclusion reason", "Basis / stage"], rows2, [8, 22, 7, 70, 10, 26, 26])

# ── S3 ──
q = [r for r in rd(os.path.join(FT, "quality_v2.csv")) if r["uid"] in t1]
assert len(q) == len(t1), (len(q), len(t1))
rows3 = [[r["uid"], label(r["uid"]), r["mmat_category"], r["S1"], r["S2"], r["Q1"], r["Q2"], r["Q3"], r["Q4"], r["Q5"], r["n_yes"], r["quality_tier"], r["note"]] for r in q]
rows3.sort(key=lambda x: x[1].lower())
sheet(wb, "S3_MMAT_items", ["UID", "Study", "MMAT category", "S1", "S2", "Item 1", "Item 2", "Item 3", "Item 4", "Item 5", "Criteria met", "Tier", "Appraiser note"],
      rows3, [8, 30, 22, 5, 5, 8, 8, 8, 8, 8, 9, 10, 60])

# ── 안내 시트 ──
ws0 = wb.create_sheet("README", 0)
for line in ["Supplementary material — Soundscape and human behaviour in urban open space (systematic review)",
             "S1_effect_inputs: effect sizes entering the four meta-analytic clusters with raw values and conversion/imputation notes (Section 2.7).",
             "S1b_september_updates: effects re-extracted or added in the September 2026 full-text update and how each was used.",
             "S2_fulltext_exclusions: reports excluded at full-text assessment with the reason (PRISMA 2020 item 16b).",
             "S3_MMAT_items: MMAT 2018 item-level judgements for the 113 included studies (Section 2.6; Y = yes, N = no, CT = can't tell).",
             "S4 (PRISMA 2020 and PRISMA-S checklists) will be added once the English text is finalised.",
             "Generated by _claude/build_supplementary_20260918.py from the project data files; the same files are deposited in the OSF project."]:
    ws0.append([line])
ws0.column_dimensions["A"].width = 120
ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
out = os.path.join(OUT, f"Supplementary_S1-S3_{ts}.xlsx")
wb.save(out)
print(f"[저장] {out} · S1 {len(s1)}+{len(upd)} · S2 {len(rows2)} · S3 {len(rows3)}")

# ── 원고 참조 문장 ──
t = open(MS, encoding="utf-8").read()


def rep(a, b):   # 재실행에도 안전(이미 반영돼 있으면 건너뛴다)
    global t
    if b in t:
        return
    assert t.count(a) == 1, (t.count(a), a[:60]); t = t.replace(a, b)


rep("보고된 신뢰구간에서 분산을 유도했다.", "보고된 신뢰구간에서 분산을 유도했다. 효과크기의 산출 근거와 변환·복원 경로는 보충자료 S1에 정리했다.")
rep("문항별 판정은 다음과 같았다.", "문항별 판정은 다음과 같았다(연구별 판정표는 보충자료 S3).")
import re
m = re.search(r"^(데이터베이스 검색에서 2,073건.*?)$", t, re.M)
if m and "보충자료 S2" not in m.group(1):
    t = t.replace(m.group(1), m.group(1) + " 전문 단계에서 배제한 연구와 사유는 보충자료 S2에 정리했다.", 1)
open(MS, "w", encoding="utf-8", newline="").write(t)
print("[원고] 2.7·3.1·3.3 에 보충자료 참조 추가")
