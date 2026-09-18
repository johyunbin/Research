# -*- coding: utf-8 -*-
"""
Paper32 — 최종 검토 1b: Table 1 의 설계·세팅 집계를 부록 B 와 같은 분류 체계로 통일 (2026-09-18)

배경: 9/17 검토 §4 #1·#2. 원고 Table 1 은 추출표 자유서술에 정규식을 돌린 집계(설계 7범주·세팅 †복수 집계)였고,
부록 B 는 table1_v2.csv 의 코딩값(설계 8범주·세팅 단일)이라 같은 113편에서 다른 수가 나왔다.
조치: build_tables_en.py 의 table1() 을 table1_v2.csv 코딩값 기준으로 바꾼 뒤(같은 날 패치), 이 스크립트가
  ① 재생성된 fulltext/table1_en.md 에서 설계·세팅 블록을 읽어 원고 Table 1 의 두 블록을 교체하고
  ② 3.2절의 세팅·설계 문장을 같은 수치로 다시 쓰며
  ③ Table 1 주석에 범주 묶음 규칙을 적는다.
수치는 전부 table1_en.md·추출표에서 읽는다(하드코딩 금지). 실행 전 build_tables_en.py 를 먼저 돌린다.
"""
import csv, os, re, sys

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
FT = os.path.join(BASE, "fulltext")
P = os.path.join(os.path.dirname(BASE), "01_논문작업", "Manuscript_KO.md")
t = open(P, encoding="utf-8").read()


def rep(a, b):
    global t
    n = t.count(a)
    if n != 1:
        sys.exit(f"STOP count={n}: {a[:80]}")
    t = t.replace(a, b)


def block(md, title):
    """table1_en.md 에서 '| **title** ...' 블록의 (라벨, n, %) 행을 읽는다."""
    lines = md.splitlines()
    i = next(k for k, l in enumerate(lines) if l.startswith(f"| **{title}**"))
    out = []
    for l in lines[i + 1:]:
        if l.startswith("| **") or not l.startswith("|"):
            break
        c = [x.strip() for x in l.strip("|").split("|")]
        out.append((c[0], int(c[1]), c[2]))
    return out


en = open(os.path.join(FT, "table1_en.md"), encoding="utf-8").read()
design = block(en, "Study design")
setting = block(en, "Setting")
N = int(re.search(r"Characteristics of the (\d+) included studies", en).group(1))
assert sum(n for _, n, _ in design) == N and sum(n for _, n, _ in setting) == N, "설계·세팅 합이 N 과 다르다"
D = dict((k, n) for k, n, _ in design)
S = dict((k, n) for k, n, _ in setting)
pct = lambda v: f"{v / N * 100:.0f}%"

# 센서·빅데이터 부분집계(현장 관찰 범주 안) — 추출표 design 머리말
verd = {r["uid"]: r["final_verdict"] for r in csv.DictReader(open(os.path.join(FT, "corpus_v4_verdicts.csv"), encoding="utf-8-sig"))}
sensor = sum(1 for r in csv.DictReader(open(os.path.join(FT, "corpus_v4_extraction.csv"), encoding="utf-8-sig"))
             if verd.get(r["uid"]) == "FINAL_INCLUDE" and re.match(r"^\s*(sensor|big[\s-]?data)", r["design"], re.I))
assert 0 < sensor <= D["Field observation (incl. sensor / big data)"]
print("N", N, "| design", D, "| setting", S, "| sensor", sensor)

# ── ① Table 1 의 설계·세팅 블록 교체 ───────────────────────────────
a = t.index("| **Study design** | | |")
b = t.index("| **Country** † | | |")
rows = ["| **Study design** | | |"] + [f"| {k} | {n} | {pct(n)} |" for k, n, _ in design]
rows += ["| **Setting** | | |"] + [f"| {k} | {n} | {pct(n)} |" for k, n, _ in setting]
t = t[:a] + "\n".join(rows) + "\n" + t[b:]

# ── ② 3.2절 문장 ─────────────────────────────────────────────
old_sent = re.search(r"세팅은 가로\(\d+편\)와 공원\(\d+편\)이 대부분이었고, .*?실험실·가상현실 실험\(\d+편\)이 뒤를 이었다\.", t)
assert old_sent, "3.2 세팅·설계 문장을 찾지 못했다"
new_sent = (f"세팅은 가로({S['Street']}편)와 공원({S['Park']}편)이 대부분이었고, 복수 세팅을 다룬 연구({S['Mixed / multiple settings']}편), "
            f"광장({S['Square / plaza']}편), 캠퍼스({S['Campus']}편), 실험실에서 재현한 옥외 장면({S['Laboratory (outdoor scene)']}편), "
            f"휴양·탐방 공간({S['Recreation area']}편), 수변({S['Waterfront']}편), 주거 옥외공간({S['Residential open space']}편)이 뒤를 이었다. "
            f"연구 설계는 관찰과 설문을 결합한 혼합 연구({D['Mixed methods (observation + survey)']}편)가 가장 많았고, "
            f"설문 연구({D['Survey']}편), 현장실험 또는 자연실험({D['Field or natural experiment']}편, {pct(D['Field or natural experiment'])}), "
            f"현장 관찰({D['Field observation (incl. sensor / big data)']}편, 이 가운데 센서·빅데이터 연구 {sensor}편), "
            f"질적 연구({D['Qualitative']}편), 실험실·가상현실 실험({D['Laboratory / VR experiment']}편)이 뒤를 이었으며 "
            f"{D['Not reported']}편은 설계를 보고하지 않았다.")
t = t.replace(old_sent.group(0), new_sent, 1)

# ── ③ Table 1 주석 ───────────────────────────────────────────
rep(f"*Note.* Percentages are of the {N} included studies.",
    f"*Note.* Percentages are of the {N} included studies. Study design and setting follow the study-level categories in Appendix B "
    "(Table B1); field or natural experiment combines field experiments and quasi-experiments, and field observation includes "
    "sensor and big-data studies.")

open(P, "w", encoding="utf-8", newline="").write(t)
print("OK — Table 1 설계·세팅 블록·3.2 문장·주석 갱신")
