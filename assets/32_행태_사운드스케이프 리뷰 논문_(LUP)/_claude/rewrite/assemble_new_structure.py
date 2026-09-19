# -*- coding: utf-8 -*-
"""
Paper32 — 리뷰 논문 문체 재작성(2026-09-19 사용자 지시)의 조립 단계

입력: rewrite/rw_1.json(초록·서론·결론) · rw_2.json(방법·결과) · rw_3.json(논의) — [{section, paras:[{ko,en}]}]
      현재 정본 01_논문작업/Manuscript_KO.md 에서 표·그림 블록, 머리말, 선언부, 참고문헌을 그대로 가져온다.
새 구조: 서론 소제목 없음 · 방법 7절 · 결과 7절 · 논의 6절 · 제목에서 RQ 라벨 제거.
출력: 새 정본(KO) + translation/en_part_1.json (절 안 순서로 한·영 대응). 이어서 assemble_en → verify_en_sync → renumber_both.
"""
import os, re, sys, json, glob, subprocess

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
TR = os.path.join(BASE, "translation")
KO_MD = os.path.join(BASE, "..", "01_논문작업", "Manuscript_KO.md")

rw = {}
for p in sorted(glob.glob(os.path.join(HERE, "rw_[0-9].json"))):
    for s in json.load(open(p, encoding="utf-8")):
        assert s["section"] not in rw, s["section"]
        rw[s["section"]] = s["paras"]

src = open(KO_MD, encoding="utf-8").read()
L = src.split("\n")


def idx(pred, start=0):
    for i in range(start, len(L)):
        if pred(L[i]):
            return i
    raise SystemExit("앵커를 찾지 못했다")


def block(a, b):
    return "\n".join(L[a:b + 1]).strip("\n")


i_abs = idx(lambda s: s.startswith("## Abstract"))
front = "\n".join(L[:i_abs]).rstrip("\n")
keywords = L[idx(lambda s: s.startswith("**Keywords**"))]
# 표·그림 블록
t1a = idx(lambda s: s.startswith("**Table 1.**")); t1b = idx(lambda s: s.startswith("*Note.*"), t1a)
t2a = idx(lambda s: s.startswith("**Table 2.**")); t2b = idx(lambda s: s.startswith("*Note.*"), t2a)
t3a = idx(lambda s: s.startswith("**Table 3.**")); t3b = idx(lambda s: s.startswith("*Note.*"), t3a)
t4a = idx(lambda s: s.startswith("**Table 4.**")); t4b = idx(lambda s: s.startswith("*Note.*"), t4a)
T1, T2, T3, T4 = block(t1a, t1b), block(t2a, t2b), block(t3a, t3b), block(t4a, t4b)
T3 = T3.replace("(Sections 2.7 and 2.9)", "(Sections 2.6 and 2.1)")
T4 = T4.replace("(Section 2.8)", "(Section 2.7)")
assert "Sections 2.6 and 2.1" in T3 and "Section 2.7" in T4
i_decl = idx(lambda s: s.startswith("## Declarations")); i_ref = idx(lambda s: s.startswith("## References"))
decl = "\n".join(L[i_decl:i_ref]).rstrip("\n")
refs = "\n".join(L[i_ref:]).rstrip("\n") + "\n"


def paras(sec):
    if sec not in rw:
        raise SystemExit(f"⚠️ 재작성 결과에 없는 절: {sec}")
    return "\n\n".join(p["ko"].strip() for p in rw[sec])


out = [front, "", "## Abstract", "", paras("## Abstract"), "", keywords, "", "---", "",
       "## 1. Introduction", "", paras("## 1. Introduction"), "", "---", "", "## 2. Methods", ""]
METHODS = ["### 2.1 Protocol and registration", "### 2.2 Eligibility criteria", "### 2.3 Search strategy", "### 2.4 Study selection",
           "### 2.5 Data extraction and quality appraisal", "### 2.6 Data synthesis", "### 2.7 Planning levers and evidence strength"]
for h in METHODS:
    out += [h, "", paras(h), ""]
out += ["---", "", "## 3. Results", ""]
R = {"### 3.1 Study selection": ["<<FIG:Fig1_PRISMA>>"],
     "### 3.2 Characteristics and quality of the included studies": ["<<PAGEBREAK>>", T1, "<<FIG:Fig7_GeoTime>>", "<<FIG:Fig8_Quality>>", "<<NOGAP>>"],
     "### 3.3 Direction of the reported associations": [],
     "### 3.4 Pooled effects in four behavioural clusters": ["<<LANDSCAPE>>", T2, "<<END LANDSCAPE>>", "<<FIG:Fig2_Forest>>", T3],
     "### 3.5 Activity and occupancy as sources of the soundscape": ["<<FIG:Fig4_DirectionMap>>"],
     "### 3.6 Measurement of behaviour and gaps in the evidence": [],
     "### 3.7 Planning levers supported by the evidence": ["<<LANDSCAPE>>", T4, "<<END LANDSCAPE>>"]}
for h, blocks in R.items():
    out += [h, "", paras(h), ""]
    for b in blocks:
        out += [b, ""]
out += ["---", "", "<<NOGAP>>", "", "## 4. Discussion", ""]
D = {"### 4.1 Sound and observable behaviour: what the evidence shows": [], "### 4.2 A reciprocal evidence framework": ["<<FIG:Fig6_Framework>>"],
     "### 4.3 Implications for planning and design": [], "### 4.4 Measuring behaviour in soundscape research": [],
     "### 4.5 Limitations": [], "### 4.6 Directions for future research": []}
for h, blocks in D.items():
    out += [h, "", paras(h), ""]
    for b in blocks:
        out += [b, ""]
out += ["## 5. Conclusions", "", paras("## 5. Conclusions"), "", "---", "", decl, "", refs]
unused = [s for s in rw if s not in set(METHODS) | set(R) | set(D) | {"## Abstract", "## 1. Introduction", "## 5. Conclusions"}]
if unused:
    raise SystemExit(f"⚠️ 새 구조에 없는 절 이름: {unused}")

# 현재 단위의 한글 → 영문(선언부처럼 다시 쓰지 않은 문단이 이어받는다)
prev = {}
_en = {}
for _p in sorted(glob.glob(os.path.join(TR, "en_part_*.json"))):
    for _r in json.load(open(_p, encoding="utf-8")):
        _en[_r["id"]] = _r["en"]
_ov = os.path.join(TR, "en_overrides.json")
if os.path.exists(_ov):
    _en.update(json.load(open(_ov, encoding="utf-8")))
for _u in json.load(open(os.path.join(TR, "units_ko.json"), encoding="utf-8"))["units"]:
    if _u["id"] in _en:
        prev[_u["text"].strip()] = _en[_u["id"]]

text = re.sub(r"\n{3,}", "\n\n", "\n".join(out))
open(KO_MD, "w", encoding="utf-8", newline="").write(text)
print(f"[정본] 새 구조로 조립 · {len(L)} → {len(text.split(chr(10)))}줄 · 재작성 절 {len(rw)}개")

subprocess.run([sys.executable, os.path.join(TR, "split_units.py")], check=True)
units = json.load(open(os.path.join(TR, "units_ko.json"), encoding="utf-8"))["units"]
by_sec = {}
for u in units:
    by_sec.setdefault(u["section"], []).append(u)
en_out = []
for secname, us in by_sec.items():
    ps = rw.get(secname)
    if ps is None:
        for u in us:
            if u["text"].strip() not in prev:
                raise SystemExit(f"⚠️ 영문 짝이 없는 단위: {secname} {u['id']} {u['text'][:40]}")
            en_out.append({"id": u["id"], "en": prev[u["text"].strip()]})
        continue
    if len(ps) != len(us):
        raise SystemExit(f"⚠️ 문단 수 불일치 {secname}: 정본 {len(us)} ↔ 재작성 {len(ps)}")
    for u, p in zip(us, ps):
        assert u["text"].strip() == p["ko"].strip(), (secname, u["id"])
        en_out.append({"id": u["id"], "en": p["en"].strip()})
for p in glob.glob(os.path.join(TR, "en_part_*.json")):
    os.remove(p)
if os.path.exists(_ov):
    os.remove(_ov)
json.dump(en_out, open(os.path.join(TR, "en_part_1.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(f"[영문 단위] {len(en_out)}개 → translation/en_part_1.json")
