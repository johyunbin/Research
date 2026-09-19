# -*- coding: utf-8 -*-
"""
Paper32 — 분량 절감 4단계: 표 주석·그림 캡션 축약, Table 4 의 "How to test locally" 열을 보충자료 S7 로 이동.
(docx 실측 10,905단어 → 목표 ≤ 10,000. 그림 캡션 733 · 표 주석 433 단어가 컸다.)
- 표 주석은 정본 md 에만 있다(Table 2·3 생성본은 행만 가진다) → md 에서 직접 교체, 영문본은 조립 때 그대로 따라온다.
- 그림 캡션은 build_docx.py CAPTIONS.
"""
import os, re, sys, json

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
KO_MD = os.path.join(BASE, "..", "01_논문작업", "Manuscript_KO.md")

NOTES = {
    "*Note.* Percentages are of the 113": (
        "*Note.* Percentages are of the {N} included studies. Design and setting follow the study-level categories in "
        "Supplementary Material S6; field or natural experiment combines field experiments and quasi-experiments, and field "
        "observation includes sensor and big-data studies. † = a study can be counted in more than one category. "
        "G1 = self-report; G2 = systematic observation; G3 = sensing, GPS, video or big-data measurement."),
    "*Note.* ▲ = retrieved by citation searching.": (
        "*Note.* ▲ = retrieved by citation searching. *n* = analytic sample for the pooled contrast. Effect sizes are Hedges' *g* "
        "(first three clusters) or *r* (sound–behaviour correlation) with 95% CI. NR = not reported (variance derived from the "
        "published CI). ‡ = video-excerpt units. § = converted from an odds ratio with Chinn's method. † = standard deviation "
        "recovered from a reported *p* value."),
    "*Note.* Estimates are Hedges'": (
        "*Note.* Hedges' *g* or *r* (sound–behaviour correlation) from REML random-effects models with the Hartung–Knapp adjustment. "
        "CI = confidence interval; PI = prediction interval. Leave-one-out rows give the range across omitted studies. CIs are not "
        "shown for *k* = 2. Analyses identical to the main analysis are not shown. Rows beginning with *Adding* include a study "
        "excluded from the main analysis or used only in sensitivity analyses (Sections 2.7 and 2.9)."),
    "*Note.* Planning evidence strength is": (
        "*Note.* Planning evidence strength is a pragmatic synthesis judgement (Section 2.8), not a validated certainty-of-evidence "
        "framework such as GRADE. Mixed = contributing studies differ in direction or the implication depends on context. "
        "MMAT (H / M / L) = contributing studies rated high, moderate and low. Moderate = may enter a design proposal with "
        "post-occupancy monitoring; Low = to be tested as a hypothesis; Very low = no prescriptive basis at present. Lever–study "
        "assignments and a local test specification for each lever are given in Supplementary Material S7."),
}

lines = open(KO_MD, encoding="utf-8").read().split("\n")
n_inc = re.search(r"Percentages are of the (\d+) included", "\n".join(lines)).group(1)
done = set()
for i, l in enumerate(lines):
    for head, new in NOTES.items():
        if l.startswith(head):
            lines[i] = new.replace("{N}", n_inc); done.add(head)
assert len(done) == 4, done

# Table 4 마지막 열 제거
col = {}
hdr = next(i for i, l in enumerate(lines) if l.startswith("| Lever | Planning action |"))
assert lines[hdr].rstrip().endswith("| How to test locally |"), lines[hdr][-60:]
i = hdr
while i < len(lines) and lines[i].startswith("|"):
    cells = lines[i].strip().strip("|").split("|")
    last = cells[-1].strip()
    m = re.match(r"\*\*(L\d+)\*\*", cells[0].strip())
    if m:
        col[m.group(1)] = last
    lines[i] = "| " + " | ".join(c.strip() for c in cells[:-1]) + " |"
    i += 1
assert len(col) == 10, col.keys()
json.dump(col, open(os.path.join(HERE, "table4_how_to_test.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
open(KO_MD, "w", encoding="utf-8", newline="").write("\n".join(lines))
print(f"[정본] 표 주석 4개 축약 · Table 4 'How to test locally' 열 {len(col)}칸 → reduce/table4_how_to_test.json")

# 그림 캡션
p = os.path.join(BASE, "build_docx.py"); s = open(p, encoding="utf-8").read()
i, j = s.index("CAPTIONS = {"), s.index("\n}\n", s.index("CAPTIONS = {")) + 3
new = '''CAPTIONS = {
    # ★ 2026-09-19 분량 절감: 캡션 733 → 약 370단어(본문·표 주석과 겹치는 설명 삭제)
    "Fig1_PRISMA": (
        "PRISMA 2020 flow diagram. Other methods combine backward and forward citation searching of the "
        f"{_FD['prisma']['ct']['seeds']} studies retained from the database search, whose records passed an automated "
        "title filter before screening, and a supplementary OpenAlex search. The two identification totals of "
        "2,073 records coincide."),
    "Fig2_Forest": (
        "Forest plots of the four clusters: (a) walking speed, (b) staying, (c) social interaction and "
        "(d) sound–behaviour correlation. Squares are study effects sized by random-effects weight, with 95% "
        "confidence intervals; diamonds are pooled estimates (REML with the Hartung–Knapp adjustment). Effect sizes "
        "are Hedges' g in (a)–(c) and r in (d). Triangles mark studies retrieved by citation searching. Prediction "
        "intervals and sensitivity analyses are given in Table 3."),
    "Fig4_DirectionMap": (
        "(a) Number of study–domain pairs classified as forward, both or reverse, by behavioural domain; percentages "
        "give the share of reverse pairs among forward and reverse pairs. (b) Evidence map of behavioural domain by "
        "sound source: each cell gives the number of study–domain pairs, with the number whose main finding was in "
        "the hypothesised direction (Section 3.4) in parentheses. A study contributes to every combination it "
        "examined. Other / unspecified = source not specified or outside the six categories."),
    "Fig6_Framework": (
        "Reciprocal evidence framework linking context, acoustic environment, soundscape appraisal and observable "
        "behaviour. It summarises the structure of the available evidence and does not represent a demonstrated "
        "closed causal feedback loop. The dashed red arrow marks reverse-direction studies in which activity and "
        "occupancy were related to soundscape appraisal rather than to a measured change in the acoustic environment. "
        "The engagement gradient is a synthesis device, not a validated behavioural scale."),
    "Fig7_GeoTime": (
        f"Distribution of the {_FD['n_included']} included studies by (a) country of data collection (multi-country "
        f"studies counted once per country; {dict(_FD['geo']['countries']).get('Not reported', 0)} studies not reporting "
        "the country are not shown), (b) publication year and direction examined (studies before 2010 combined), and "
        "(c) behavioural measurement method by period (G1 = self-report; G2 = systematic observation; G3 = sensing, "
        "GPS, video or big-data measurement; studies using several methods are counted in each)."),
    "Fig8_Quality": (
        "Methodological quality appraised with MMAT 2018. (a) Studies rated high (4–5 criteria met), moderate (3) or "
        "low (0–2) by MMAT category. (b) Share of studies rated Yes, Can't tell or No on selected items; item numbers "
        "follow MMAT 2018 (first digit = study category, second = criterion), and fractions give studies meeting the "
        "criterion over studies to which it applies."),
}
'''
s = s[:i] + new + s[j:]
open(p, "w", encoding="utf-8", newline="").write(s)
import ast; ast.parse(s)
print("[캡션] build_docx.py CAPTIONS 6개 축약")

# 검증기: 3.1 축약으로 빠진 '인용추적 기여율' 필수 항목 제거
p = os.path.join(BASE, "verify_manuscript.py"); v = open(p, encoding="utf-8").read()
a = '            f"인용추적 기여율 {round(n_ct / n_db * 100)}%": rf"(?<!\\d){round(n_ct / n_db * 100)}%",\n'
if a in v:
    v = v.replace(a, "            # (2026-09-19 분량 절감: 3.1 의 '인용 추적 기여율 20%' 문장을 뺐다 — 필수 항목에서 제외)\n")
    open(p, "w", encoding="utf-8", newline="").write(v); print("[검증기] 필수 항목 1개 제외")
else:
    print("[검증기] 대상 줄을 찾지 못함 — 수동 확인 필요")
