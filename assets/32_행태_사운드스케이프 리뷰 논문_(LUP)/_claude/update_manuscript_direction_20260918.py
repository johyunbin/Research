# -*- coding: utf-8 -*-
"""
Paper32 — 최종 검토 4단계 B (2026-09-18): 결과 방향 집계(D2)·역방향 분해(D8)·용어 개명(D-M)·Fig. 7 기타 열(D-J)·부록 C 연결

자료(하드코딩 없음):
  fulltext/direction_coding/direction_coding_merged.csv  — 연구 × 도메인 결과 방향 코딩(코딩북 CODEBOOK_20260918.md)
  fulltext/table1_v2.csv                                 — 포함 연구·도메인·방향·MA 참여
  figures/fig_data.json                                  — Fig. 7 셀·기타 레코드 수
  fulltext/references_numbered.md                        — 현재 참고문헌 번호(부록 B 번호 부여 뒤 실행)
반영:
  ① 3.4~3.9 → 3.5~3.10 재번호(제목·"3.x절" 참조) ② 3.4 "Direction of reported findings" 신설
  ③ 2.7 제목·방향 집계 방법 문단 ④ 2.9 SWiM 문장 ⑤ 3.6 조합 개명·역방향 분해·연구 단위 비율
  ⑥ 3.9 증거 지도 문장 ⑦ 3.10 부록 C 연결 ⑧ 초록·4.1·4.6·5장 ⑨ build_docx.py 캡션(Fig. 5·7)
실행 뒤: insert_citations.py(재번호) → verify 2종 → build_docx.py
"""
import os, re, csv, json, sys, collections

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
FT = os.path.join(BASE, "fulltext")
MS = os.path.join(BASE, "..", "01_논문작업", "Manuscript_KO.md")
C = collections.Counter


def rep(t, a, b, n=1):
    assert t.count(a) == n, f"앵커 {t.count(a)}회(기대 {n}): {a[:70]!r}"
    return t.replace(a, b)


def pct(a, b):
    return f"{a / b * 100:.0f}"


# ── 자료 ──────────────────────────────────────────────────────────────
rows = list(csv.DictReader(open(os.path.join(FT, "direction_coding", "direction_coding_merged.csv"), encoding="utf-8-sig")))
t1 = {r["uid"]: r for r in csv.DictReader(open(os.path.join(FT, "table1_v2.csv"), encoding="utf-8-sig"))
      if r["verdict"] == "FINAL_INCLUDE"}
fd = json.load(open(os.path.join(BASE, "figures", "fig_data.json"), encoding="utf-8"))
assert {r["uid"] for r in rows} == set(t1), "코딩 uid 집합이 포함 연구와 다르다"
n_inc = len(t1)
dirc = C(r["direction"] for r in t1.values())
pairs = C()
for r in t1.values():
    for d in (x.strip() for x in r["behaviour_domain"].split(";") if x.strip()):
        pairs[r["direction"]] += 1
n_dir = pairs["forward"] + pairs["reverse"]
assert n_dir == fd["direction"]["n_directional"] and pairs["reverse"] == fd["direction"]["total_reverse"]

fwd = [r for r in rows if r["direction_used"] == "forward"]
fwd_det = [r for r in fwd if r["finding_code"] != "NA"]
fc = C(r["finding_code"] for r in fwd_det)
dom_pct = {}
for d in ("movement", "staying", "space-use", "activity", "social"):
    s = [r for r in fwd_det if r["domain"] == d]
    dom_pct[d] = (sum(r["finding_code"] == "supports" for r in s), len(s))
mm_pct = {}
for m in ("high", "moderate", "low"):
    s = [r for r in fwd_det if r["mmat"] == m]
    mm_pct[m] = (sum(r["finding_code"] == "supports" for r in s), len(s))
ma_uids = {u for u, r in t1.items() if re.fullmatch(r"MA[1-4]", r["in_ma"].strip())}   # 주분석 기여 17편(민감도 전용 표기 제외)
assert len(ma_uids) == 17, len(ma_uids)
non_ma = [r for r in fwd_det if r["uid"] not in ma_uids]
nm_sup = sum(r["finding_code"] == "supports" for r in non_ma)
con_uids = sorted({r["uid"] for r in fwd if r["finding_code"] == "contradicts"})
rev = [r for r in rows if r["direction_used"] == "reverse"]
rev_det = [r for r in rev if r["finding_code"] != "NA"]
rc = C(r["finding_code"] for r in rev_det)
assert rc["contradicts"] == 0
rev_only = [r for r in rev if t1[r["uid"]]["direction"] == "reverse"]
assert len(rev_only) == pairs["reverse"], (len(rev_only), pairs["reverse"])
rt = C(r["reverse_outcome_type"] for r in rev_only)
narrow = rt["acoustic"] + rt["both"]
n_rev_studies = dirc["reverse"]
n_any_rev = dirc["reverse"] + dirc["both"]
n_other = fd["evidence_map"]["n_other_records"]
assert len(fd["evidence_map"]["cols"]) == 7 and "cells_supports" in fd["evidence_map"]

# 도메인 라벨(한글)
DK = {"movement": "이동", "staying": "체류", "space-use": "공간이용", "activity": "활동", "social": "사회적 상호작용"}
dom_sorted = sorted(dom_pct, key=lambda d: -dom_pct[d][0] / dom_pct[d][1])
hi1, hi2, lo = dom_sorted[0], dom_sorted[1], dom_sorted[-1]


def wa(word):   # 받침 유무에 따른 조사 "와/과"
    return "와" if (ord(word[-1]) - 0xAC00) % 28 == 0 else "과"

# ── 인용 번호(현재 참고문헌) ──────────────────────────────────────────
uid_doi = {}
cra = json.load(open(os.path.join(FT, "appendix_b_crossref_all.json"), encoding="utf-8"))
for u, v in cra.items():
    if isinstance(v, dict) and v.get("doi"):
        uid_doi[u] = v["doi"].lower().rstrip(".")
look = json.load(open(os.path.join(FT, "appendix_b_author_lookup.json"), encoding="utf-8"))
for u, v in look.items():
    if isinstance(v, dict) and v.get("doi"):
        uid_doi.setdefault(u, v["doi"].lower().rstrip("."))
for r in csv.DictReader(open(os.path.join(FT, "references.csv"), encoding="utf-8-sig")):
    if r.get("doi"):
        uid_doi[r["uid"]] = r["doi"].lower().rstrip(".")
refnum, refhead = {}, {}
for m in re.finditer(r"^\[(\d+)\] (.+)$", open(os.path.join(FT, "references_numbered.md"), encoding="utf-8").read(), re.M):
    d = re.search(r"doi:(\S+)", m.group(2))
    if d:
        refnum[d.group(1).lower().rstrip(".")] = int(m.group(1))
    refhead[m.group(2)[:24]] = int(m.group(1))
MANUAL_HEAD = {"137": "Beeco JA, Hallo JC, Bal", "760": "Alishahi R, Sadeghi AR,"}


def cite(uids):
    ns = []
    for u in uids:
        if u in MANUAL_HEAD:
            ns.append(next(n for h, n in refhead.items() if h.startswith(MANUAL_HEAD[u])))
        else:
            ns.append(refnum[uid_doi[u]])
    return "[" + ",".join(str(n) for n in sorted(set(ns))) + "]"


# ── 원고 ──────────────────────────────────────────────────────────────
t = open(MS, encoding="utf-8").read()
assert "### 3.4 Meta-analyses (RQ1)" in t and "### 3.9 Planning levers" in t

# ① 재번호(내림차순 — 연쇄 치환 방지)
for old in (9, 8, 7, 6, 5, 4):
    new = old + 1
    h_old, h_new = f"### 3.{old} ", f"### 3.{new} "
    assert t.count(h_old) == 1, h_old
    t = t.replace(h_old, h_new)
    n = len(re.findall(rf"(?<![\d.])3\.{old}절", t))
    t = re.sub(rf"(?<![\d.])3\.{old}절", f"3.{new}절", t)
    print(f"[재번호] 3.{old} → 3.{new} (절 참조 {n}건)")

# ② 3.4 신설 — 방향 집계
fwd_both = sum(1 for r in fwd if t1[r["uid"]]["direction"] == "both")
rev_both = sum(1 for r in rev if t1[r["uid"]]["direction"] == "both")
p1 = (f"메타분석에 포함되지 않은 연구까지 포함해, 각 연구–도메인 조합(study–domain pair)의 주요 결과가 2.7절의 가설 방향과 맞는지 집계했다. "
      f"양방향 연구의 조합은 순방향 결과와 역방향 결과를 각각 한 건으로 세었으므로(순방향 {fwd_both}건, 역방향 {rev_both}건) 여기서 세는 조합 수는 3.7절의 {sum(pairs.values())}건과 다르다. "
      f"순방향 결과가 있는 조합 {len(fwd)}건 가운데 방향을 판정할 수 있는 {len(fwd_det)}건 중 {fc['supports']}건({pct(fc['supports'], len(fwd_det))}%)이 "
      f"가설 방향의 결과를 보고했고, {fc['contradicts']}건은 반대 방향, {fc['null']}건은 유의한 관계 없음, {fc['mixed']}건은 같은 도메인 안에서 결과가 갈렸다. "
      f"메타분석에 기여한 {len(ma_uids)}편을 제외해도 가설 방향의 비율은 {pct(nm_sup, len(non_ma))}%({nm_sup}/{len(non_ma)}건)로 비슷했다. "
      f"도메인별로 가설 방향의 비율은 {DK[hi1]}({pct(*dom_pct[hi1])}%){wa(DK[hi1])} {DK[hi2]}({pct(*dom_pct[hi2])}%)에서 높았고 {DK[lo]}({pct(*dom_pct[lo])}%)에서 가장 낮았다. "
      f"MMAT 등급별로는 high {pct(*mm_pct['high'])}%, moderate {pct(*mm_pct['moderate'])}%, low {pct(*mm_pct['low'])}%로, "
      f"방법론적 질이 높을수록 가설 방향의 비율이 낮아지는 경향은 없었다.")
p2 = (f"반대 방향의 결과 {fc['contradicts']}건은 {len(con_uids)}편에서 나왔다. 이 가운데 세 편{cite(['951', '1020', '1053'])}은 음압이나 교통소음이 높은 지점에서 "
      f"러닝, 활동 강도, 자연 관찰 활동이 더 많았다는 횡단 관찰로, 저자들은 활동이 소리를 만드는 역방향 해석이나 소음이 많은 고밀도 지역에 대한 선호를 가능한 설명으로 "
      f"제시했다. 나머지 두 편은 정온한 야간 산행에서 대화가 줄었다는 결과{cite(['137'])}와 반밀폐형 광장에서 청각 평가가 좋을수록 상호작용의 체류시간이 짧았다는 "
      f"결과{cite(['1258'])}였다.")
p3 = (f"역방향 결과가 있는 조합 {len(rev)}건 가운데 판정할 수 있는 {len(rev_det)}건 중 {rc['supports']}건({pct(rc['supports'], len(rev_det))}%)에서 활동, 점유, 군중과 "
      f"음환경 또는 사운드스케이프 평가 사이에 유의한 연관이 보고됐고, {rc['null']}건은 연관이 없었으며, {rc['mixed']}건은 결과가 갈렸다. 역방향 결과의 종류는 3.7절에서 나눈다. "
      f"이 집계는 효과의 크기와 정밀도를 반영하지 않으므로, 정량 합성이 가능했던 네 클러스터의 결과(3.5절)를 대신하지 않는다.")
assert set(con_uids) == {"137", "951", "1020", "1053", "1258"}, con_uids   # 문장이 지목하는 연구와 코딩이 같아야 한다
t = rep(t, "<<NOGAP>>\n\n### 3.5 Meta-analyses (RQ1)\n",
        "<<NOGAP>>\n\n### 3.4 Direction of reported findings\n\n" + p1 + "\n\n" + p2 + "\n\n" + p3 + "\n\n### 3.5 Meta-analyses (RQ1)\n")

# ③ 2.7 제목·방법 문단
m27 = ("정량 합성에 앞서 모든 포함 연구의 연구–도메인 조합(한 연구가 다룬 행태 도메인마다 한 건)에 대해 주요 결과의 방향을 집계했다(효과 방향에 따른 투표 계수{{campbell2020}}). "
       "순방향 가설은 불리한 음환경(소음, 높은 음압, 교통음)이 그 도메인의 관여 행태를 줄이거나 회피를 늘리고 유리한 음환경(자연음, 정온, 맥락에 맞는 음악)이 관여 행태를 "
       "늘린다는 것이고, 역방향 가설은 활동, 점유, 군중이 많을수록 음압이나 사건성이 높아지거나 사운드스케이프 평가가 달라진다는 것이다. 각 조합은 추출한 주요 결과와 "
       "필요한 경우 원문을 근거로 지지, 반대, 유의한 관계 없음, 혼재, 판정 불가 가운데 하나로 코딩했고, 저자가 유의하다고 보고했거나 효과 방향이 분명한 기술 통계만 "
       "방향 코드로 삼았다. 역방향 조합에는 결과가 음향 측정인지 사운드스케이프 평가인지도 기록했다. 이 집계는 효과의 크기와 정밀도를 반영하지 않으므로 정량 합성을 "
       "대신하지 않으며, 판정 기록은 OSF 프로젝트에 공개한다.")
t = rep(t, "### 2.7 Meta-analysis\n\n같은 행태 결과를", "### 2.7 Synthesis and meta-analysis\n\n" + m27 + "\n\n같은 행태 결과를")

# ④ 2.9
t = rep(t, "등록한 SWiM 지침에 따른 서술 종합과 harvest plot 대신 증거 지도와 방향별 집계로 제시했다.",
        "등록한 SWiM 지침의 서술 종합은 harvest plot 대신 결과 방향의 집계(3.4절)와 증거 지도로 제시했으며, 결과 방향의 집계는 검토 단계에서 추가했다.")

# ⑤ 3.7(구 3.6) — 조합 개명·연구 단위·역방향 분해
old = ("113편에서 추출한 연구–도메인 레코드(study–domain record, 한 연구가 다룬 행태 도메인마다 한 건) 248건 가운데 120건은 순방향(소리 → 행태), 88건은 역방향(행태 → 소리), "
       "40건은 양방향이었다. 순방향 또는 역방향으로 분류된 208건 중 역방향은 88건(42%)이었고, 양방향 레코드까지 분모에 포함하면 35%였다.")
assert pairs == C({"forward": 120, "reverse": 88, "both": 40}), pairs
new = (f"{n_inc}편에서 추출한 연구–도메인 조합(study–domain pair, 한 연구가 다룬 행태 도메인마다 한 건) {sum(pairs.values())}건 가운데 {pairs['forward']}건은 순방향(소리 → 행태), "
       f"{pairs['reverse']}건은 역방향(행태 → 소리), {pairs['both']}건은 양방향이었다. 순방향 또는 역방향으로 분류된 {n_dir}건 중 역방향은 {pairs['reverse']}건({pct(pairs['reverse'], n_dir)}%)이었고, "
       f"양방향 조합까지 분모에 포함하면 {pct(pairs['reverse'], sum(pairs.values()))}%였다. 연구 단위로는 역방향 연구가 {n_rev_studies}편({pct(n_rev_studies, n_inc)}%)이었고 "
       f"양방향 연구 {dirc['both']}편을 더하면 {n_any_rev}편({pct(n_any_rev, n_inc)}%)이었다. 역방향 조합 {pairs['reverse']}건 가운데 결과가 음압이나 음원 구성 같은 음향 측정인 "
       f"것은 {rt['acoustic']}건, 음향 측정과 사운드스케이프 평가를 함께 다룬 것은 {rt['both']}건이었고, 나머지 {rt['appraisal']}건은 사운드스케이프 평가만을 결과로 삼았다. "
       f"역방향을 음향 측정 결과로 좁혀 정의하면 그 비중은 {n_dir}건 중 {narrow}건({pct(narrow, n_dir)}%)이다.")
t = rep(t, old, new)
t = rep(t, "역방향 레코드의 비중은 행태 도메인에 따라 달랐다(Fig. 5). 이동(순방향 35건, 역방향 9건)에서는 순방향 레코드가 훨씬 많았고",
        "역방향 조합의 비중은 행태 도메인에 따라 달랐다(Fig. 5). 이동(순방향 35건, 역방향 9건)에서는 순방향 조합이 훨씬 많았고")

# ⑥ 3.9(구 3.8) 증거 지도
t = rep(t, "나머지 두 도메인의 레코드 4건은 모두 2편에서 나왔다.",
        f"나머지 두 도메인의 조합 4건은 모두 2편에서 나왔다. 음원을 특정하지 않았거나 여섯 범주에 속하지 않는 조합은 {n_other}건이었다. "
        "각 칸에는 3.4절의 집계에서 가설 방향의 결과를 보고한 조합의 수를 괄호 안에 함께 표시했다.")

# ⑦ 3.10(구 3.9) 부록 C
t = rep(t, "계획 근거 강도(2.8절)를 정리한 것이다.", "계획 근거 강도(2.8절)를 정리한 것이며, 각 레버에 기여한 연구의 목록은 Appendix C에 있다.")

# ⑧ 초록·4.1·4.6·5장
NP = pct(narrow, n_dir)
t = rep(t, "연구–도메인 레코드 208건 중 88건(42%)이 역방향이었으며, 공간이용과 활동에서는 역방향 레코드가 순방향과 같거나 더 많았다.",
        f"메타분석 밖의 연구까지 포함한 방향 집계에서는 순방향 결과를 판정할 수 있는 연구–도메인 조합 {len(fwd_det)}건 중 {fc['supports']}건({pct(fc['supports'], len(fwd_det))}%)이 "
        f"가설 방향의 결과를 보고했으나, 이 집계는 효과의 크기를 반영하지 않는다. 연구–도메인 조합 {n_dir}건 중 {pairs['reverse']}건({pct(pairs['reverse'], n_dir)}%)이 역방향이었고(음향 측정 결과로 좁히면 {NP}%, "
        f"연구 단위로는 {pct(n_rev_studies, n_inc)}%), 공간이용과 활동에서는 역방향 조합이 순방향과 같거나 더 많았다.")
t = rep(t, "네 클러스터의 예측구간은 모두 0을 포함했다(3.5절, 3.6절). 연구–도메인 레코드의 42%가 역방향이었고",
        f"네 클러스터의 예측구간은 모두 0을 포함했다(3.5절, 3.6절). 메타분석 밖의 연구까지 포함한 방향 집계에서는 순방향 조합의 {pct(fc['supports'], len(fwd_det))}%가 "
        f"가설 방향의 결과를 보고했고(효과의 크기를 반영하지 않는 집계), 이 비율은 MMAT 등급에 따라 단조롭게 달라지지 않았다(3.4절). 연구–도메인 조합의 {pct(pairs['reverse'], n_dir)}%(음향 측정 결과 기준 {NP}%, "
        f"연구 단위 {pct(n_rev_studies, n_inc)}%)가 역방향이었고")
t = rep(t, "이 규칙이 역방향 레코드의 비중을 높였을 수 있다.",
        "이 규칙이 역방향 조합의 비중을 높였을 수 있다. 결과 방향의 집계는 효과의 크기와 정밀도를 반영하지 않는 투표 계수이며, 유의한 결과가 더 자주 보고되는 경향이 "
        "있다면 가설 방향의 비율이 과대평가된다.")
t = rep(t, "연구–도메인 레코드 208건 중 88건(42%)이 행태나 활동에서 음환경 또는 사운드스케이프로 향했다.",
        f"연구–도메인 조합 {n_dir}건 중 {pairs['reverse']}건({pct(pairs['reverse'], n_dir)}%)이 행태나 활동에서 음환경 또는 사운드스케이프로 향했고, "
        f"음향 측정 결과로 좁혀도 {NP}%였다.")
open(MS, "w", encoding="utf-8", newline="").write(t)

# ⑨ 캡션
p = os.path.join(BASE, "build_docx.py"); d = open(p, encoding="utf-8").read()
d = rep(d, '        "Evidence map of behavioural domain by sound source. Each cell gives the number of included "\n'
           '        "studies that examined the combination, and darker shading indicates more studies. A study "\n'
           '        "contributes to every combination it examined, so cell counts do not sum to the number of "\n'
           '        "included studies."),\n',
           '        "Evidence map of behavioural domain by sound source. Each cell gives the number of study–domain "\n'
           '        "pairs that examined the combination, with the number of pairs whose main finding was in the "\n'
           '        "hypothesised direction (Section 3.4) in parentheses; darker shading indicates more pairs. A study "\n'
           '        "contributes to every combination it examined, so cell counts do not sum to the number of "\n'
           '        "included studies. Other / unspecified = sound source not specified or outside the six categories."),\n')
d = rep(d, '"Direction of the relationship examined, by behavioural domain. Bars show the number of "\n'
           '        "study × behavioural-domain records classified as forward',
           '"Direction of the relationship examined, by behavioural domain. Bars show the number of "\n'
           '        "study–domain pairs classified as forward')
d = rep(d, '"to the right of each bar is the share of reverse records among forward and reverse records."',
           '"to the right of each bar is the share of reverse pairs among forward and reverse pairs."')
open(p, "w", encoding="utf-8", newline="").write(d)

# ── 보고 ──
left = [l[:90] for l in t.split("\n") if "레코드" in l and not any(k in l for k in ("스크리닝", "중복", "인용 추적", "추출 양식", "체계적으로 종합"))]
print("[남은 '레코드' 줄(PRISMA 용법 제외)]", len(left))
for l in left:
    print("   ", l)
print(f"[수치] 순방향 판정 {len(fwd_det)} 지지 {fc['supports']}({pct(fc['supports'], len(fwd_det))}%) 반대 {fc['contradicts']} 무관 {fc['null']} 혼재 {fc['mixed']} | "
      f"비MA {nm_sup}/{len(non_ma)} | MMAT {mm_pct} | 도메인 {dom_pct}")
print(f"[수치] 역방향 판정 {len(rev_det)} 지지 {rc['supports']} 무관 {rc['null']} 혼재 {rc['mixed']} | 역방향 88 분해 {dict(rt)} 좁은 정의 {narrow}/{n_dir}={NP}% | "
      f"연구 단위 {n_rev_studies}/{n_inc} · {n_any_rev}/{n_inc} | 기타 {n_other}")
print("[완료] Manuscript_KO.md · build_docx.py 갱신 — 다음: insert_citations.py → verify → build_docx.py")
