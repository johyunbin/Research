# -*- coding: utf-8 -*-
"""
Paper32 — 참고문헌 APA 7 변환 2단계: 본문 인용 [n] → 저자–연도, 참고문헌 목록 → APA 7 알파벳순

입력  : apa/refs_apa_raw.json(build_apa_refs.py) · 번호식 정본 old/Manuscript_KO_numbered_20260920.md ·
        번호식 영문 단위 apa/numbered_backup/en_part_1.json · 보충자료 docx(포함 연구 113편의 DOI — 별표 표시용)
출력  : 01_논문작업/Manuscript_KO.md(본문 인용·참고문헌 교체) · translation/en_part_1.json(영문 단위의 인용 교체)
        apa/refs_apa.json(라벨·연도 접미사·정렬 순서 포함) · apa/conversion_log.md(인용마다 앞뒤 문맥 — 검토용)
        → 이어서 split_units.py · assemble_en.py · verify_en_sync.py
규칙  : APA 7 — 1인 "Family", 2인 "A & B"(서술형은 "A and B"/"A와 B"), 3인 이상 "A et al."(서술형 한글은 "A 등").
        같은 라벨·같은 해는 a/b. 한 괄호 안은 라벨 알파벳순, 같은 라벨은 연도만 이어 쓴다.
        서술형 판정 = 인용 표지 바로 앞에 그 문헌의 저자 라벨이 적혀 있을 때(그 밖에는 괄호형).
        포함 연구의 별표 표시(APA 의 메타분석 포함 문헌 표시 방식)는 MARK_INCLUDED 로 켜고 끈다 — 현재 끔(사용자 결정 2026-09-20).
"""
import os, re, sys, json, glob, unicodedata, collections
from docx import Document

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
WORK = os.path.join(BASE, "..", "01_논문작업")
KO_SRC = os.path.join(WORK, "old", "Manuscript_KO_numbered_20260920.md")
KO_DST = os.path.join(WORK, "Manuscript_KO.md")
EN_SRC = os.path.join(HERE, "numbered_backup", "en_part_1.json")
EN_DST = os.path.join(BASE, "translation", "en_part_1.json")
TOK = re.compile(r"\s?\[(\d+(?:,\s?\d+)*)\]")
# 포함 연구 별표: LUP Guide §2.3 은 APA 6판 §6.26 방식을 요구하지만, 사용자가 준 LUP 리뷰 예시 4편은 모두 쓰지 않는다.
# 사용자 결정(2026-09-20): "일반적인 표현이 아니다" → 별표와 목록 머리 안내문을 뺀다. 포함 연구 전체 목록은 보충자료 Table S2.
MARK_INCLUDED = False
NOTE = ("References marked with an asterisk indicate studies included in the review. "
        "The full list of included studies is given in Supplementary Table S2.")

# 제목이 Title Case 로 등록된 서지 → APA 의 문장형 대소문자(고유명사·약어는 유지). 키 = Crossref 제목(소문자)
SENTENCE_CASE = {t.lower(): t for t in [
    "The sonic environment of cities",
    "Considering sound in planning and designing public spaces",
    "On the person-place interaction and its relationship with the responses/outcomes of listeners of urban soundscape (compared cases of Lisbon and Bogotá): Contextual and semiotic aspects",
    "Effect of traffic noise and relaxations sounds on pedestrian walking speed",
    "Noise levels due to commercial and leisure activities in urban areas: Experimental validation of a numerical model fed with crowd density estimation using computer vision",
    "An investigation of soundscape factors influencing perceptions of square dancing in urban streets: A case study in a county level city in China",
    "Distribution theory for Glass's estimator of effect size and related estimators",
    "A re-evaluation of random-effects meta-analysis",
    "Towards an evidence-based model for assessing urban squares as social places",
    "Thermal–acoustic interaction impacts on crowd behaviors in an urban park",
    "Influence of music on the behaviors of crowd in urban open public spaces",
    "Estimation of the occurrence and significance of noise effects on pedestrians using acoustic variables related to sound energy in urban environments",
    "Exploring the impact of visual and aural elements in urban parks on human behavior and emotional responses",
    "Multisensory interactions in greenway plazas of differing openness and effects on user behaviors",
    "Examining the associations between oases soundscape components and walking speed: Correlation or causation?",
    "An experimental study on the influence of soundscapes on people’s behaviour in an open public space",
    "Research on the effect of rural composite environments on the spatiotemporal behavior and perception of the elderly: A case study of Qingdao, China",
    "A low cost IoT cyber-physical system for vehicle and pedestrian tracking in a smart campus",
    "Soundscape perceptions and preferences for different groups of users in urban recreational forest parks",
    "Effects of sound source landscape in urban forest park on alleviating mental stress of visitors: Evidence from Huolu Mountain Forest Park, Guangzhou",
    "Effects of changed aircraft noise exposure on the use of outdoor recreational areas",
    "Soundtracking the public space: Outcomes of the Musikiosk soundscape intervention",
    "The role of soundscape in nature-based rehabilitation: A patient perspective",
    "How urban parks offer opportunities for physical activity in Dublin, Ireland",
    "EnvironZen: Immersive soundscapes via augmented footstep sounds in urban areas",
    "Environmental features influence walking speed: The effect of urban greenery",
    "Cross-national comparison of soundscape in urban public open spaces between China and Croatia",
    "WHO Environmental Noise Guidelines for the European Region: A systematic review on environmental noise and annoyance",
    "WHO Environmental Noise Guidelines for the European Region: A systematic review on environmental noise and effects on sleep",
    "Influence of contextual factors on soundscape in urban open spaces",
    "Exploring acoustic-visual perception and satisfaction in urban parks: Based on behavioral analysis",
    "Understanding the role of visitor behavior in soundscape restorative experiences in urban parks",
    "The impact of soundscape on pedestrian comfort, perception and walking experience in Béjaïa, Algeria",
    "White spaces unveiled: Investigating the restorative potential of environmentally perceived characteristics in urban parks during winter",
    "Sustainable design of running friendly streets: Environmental exposures predict runnability by volunteered geographic information and multilevel model approaches",
]}


# ★ 재실행 보호: 이 스크립트는 번호식 보관본에서 정본을 다시 만든다. 변환 뒤에 정본(Manuscript_KO.md·en_part_1.json)을
#   손본 적이 있으면 그 수정이 사라지므로, 마지막 변환 결과와 지금 파일이 다르면 --force 없이는 멈춘다.
import hashlib
_MARK = os.path.join(HERE, ".converted_sha")


def _sha(*paths):
    h = hashlib.sha256()
    for q in paths:
        h.update(open(q, "rb").read())
    return h.hexdigest()


if os.path.exists(_MARK) and "--force" not in sys.argv:
    if open(_MARK).read().strip() != _sha(KO_DST, EN_DST):
        raise SystemExit("⚠️ 변환 뒤에 정본이 수정됐다 — 다시 변환하면 그 수정이 사라진다. 서지만 고치려면 정본을 직접 고치고, 정말 다시 변환하려면 --force")


def norm(s):
    s = unicodedata.normalize("NFKD", s)
    return "".join(c for c in s if not unicodedata.combining(c)).lower()


def title_of(apa):
    m = re.search(r"\)\. (.+?)([.?!]) \*", apa)
    return (m.group(1), m.group(2)) if m else (None, None)


# ── 1. 서지 다듬기: 문장형 제목 · 포함 연구 표시 · 라벨 · a/b ──
refs = json.load(open(os.path.join(HERE, "refs_apa_raw.json"), encoding="utf-8"))
n_sc = 0
for r in refs:
    t, end = title_of(r["apa"])
    if t and (t + (end if end != "." else "")).lower() in SENTENCE_CASE or (t and t.lower() in SENTENCE_CASE):
        key = (t + end).lower() if (t + end).lower() in SENTENCE_CASE else t.lower()
        new = SENTENCE_CASE[key]
        r["apa"] = r["apa"].replace(t + end + " *", new + ("" if new.endswith(("?", "!")) else ".") + " *", 1)
        n_sc += 1
    elif t and t[:1].islower():
        r["apa"] = r["apa"].replace(t, t[:1].upper() + t[1:], 1)
print(f"[제목] 문장형으로 바꾼 서지 {n_sc}건(목록 {len(SENTENCE_CASE)}건)")
assert n_sc == len(SENTENCE_CASE), "문장형 제목 목록 중 맞지 않은 것이 있다"

sup = sorted(glob.glob(os.path.join(WORK, "supplementary", "Supplementary_material_*.docx")))[-1]
_num = os.path.join(WORK, "old", "Supplementary_material_numbered_20260920.docx")     # 보충자료 서지를 APA 로 바꾸기 전 판(번호식 서지 = DOI·제목 위치가 일정)
if os.path.exists(_num):
    sup = _num
inc_doi, inc_title = set(), set()
for p in Document(sup).paragraphs:
    m = re.match(r"^\[S\d+\] (.+)$", p.text.strip())
    if m:
        d = re.search(r"doi:(\S+?)\.?$", m.group(1))
        if d:
            inc_doi.add(d.group(1).lower())
        inc_title.add(norm(m.group(1).split(". ")[1])[:60])
assert len(inc_doi) + 5 >= 108, len(inc_doi)
for r in refs:
    r["included"] = bool((r["doi"] and r["doi"] in inc_doi) or norm(r["vanc"].split(". ")[1])[:60] in inc_title)
print(f"[포함 연구] 참고문헌 {len(refs)}건 가운데 {sum(r['included'] for r in refs)}건(보충자료의 포함 연구 목록 {len(inc_title)}건과 DOI·제목 대조)")

def label_of(r, k=1, narr=None):
    """저자 라벨. k = 'et al.' 앞에 적는 이름 수(같은 라벨·같은 해인데 저자 구성이 다르면 구별될 때까지 늘린다 — APA 7 §8.18).
    narr: None 괄호형 · 'en' 영문 서술형 · 'ko' 한글 서술형"""
    a = r["authors"]
    if len(a) == 1:
        return a[0]
    if len(a) == 2:
        return f"{a[0]} & {a[1]}" if narr is None else (f"{a[0]} and {a[1]}" if narr == "en" else None)   # 한글은 본문의 '과/와' 를 그대로 둔다
    if k == 1:
        return f"{a[0]} 등" if narr == "ko" else f"{a[0]} et al."
    if k >= len(a) - 1:                                   # 한 명만 줄어들 바에는 전원을 적는다
        if narr == "ko":
            return ", ".join(a[:-1]) + ("와 " if a[-2][-1].lower() in "aeiouy" else "과 ") + a[-1]      # 한글 2인 표기(Meng과 Kang)와 같은 방식
        return ", ".join(a[:-1]) + (", & " if narr is None else ", and ") + a[-1]
    return ", ".join(a[:k]) + (" 등" if narr == "ko" else ", et al.")


for r in refs:
    r["k"] = 1
groups = collections.defaultdict(list)
for r in refs:
    groups[(label_of(r), r["year"])].append(r)
for (lab, yr), g in groups.items():
    teams = {tuple(x["authors"]) for x in g}
    if len(g) > 1 and len(teams) > 1:
        k = 1
        while True:
            k += 1
            labs = {}
            for x in g:
                labs.setdefault(label_of(x, k), set()).add(tuple(x["authors"]))
            if all(len(v) == 1 for v in labs.values()) or k > 6:
                break
        for x in g:
            x["k"] = k
        print(f"  [이름 확장] {lab} {yr}: " + " · ".join(f"[{x['num']}]→{label_of(x, k)}" for x in g))
for r in refs:
    r["label"] = label_of(r, r["k"])
groups = collections.defaultdict(list)
for r in refs:
    groups[(r["label"], r["year"])].append(r)
for (lab, yr), g in groups.items():
    if len(g) > 1:
        assert len({tuple(x["authors"]) for x in g}) == 1, (lab, yr)
        g.sort(key=lambda x: re.sub(r"^(the|an|a) ", "", norm(title_of(x["apa"])[0] or "")))   # APA: 제목 순, 머리의 관사는 세지 않는다
        for k, x in enumerate(g):
            x["suffix"] = "abcdefgh"[k]
            x["apa"] = x["apa"].replace(f"({yr}).", f"({yr}{x['suffix']}).", 1)
        print(f"  [a/b] {lab} {yr}: " + " · ".join(f"[{x['num']}]→{yr}{x['suffix']}" for x in g))
for r in refs:
    r["cy"] = r["year"] + r.get("suffix", "")
by = {r["num"]: r for r in refs}


def sort_key(r):
    people = re.findall(r"([^,&(]+?), ((?:[A-ZÀ-Ž]\.[ \-]?)+)", r["apa"].split(" (")[0]) or [(r["authors"][0], "")]
    return ([(norm(f.strip()), norm(i)) for f, i in people], r["cy"], norm(title_of(r["apa"])[0] or ""))


ordered = sorted(refs, key=sort_key)
for k, r in enumerate(ordered, 1):
    r["order"] = k
json.dump(ordered, open(os.path.join(HERE, "refs_apa.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)


# ── 2. 본문 인용 ──
def old_narr_labels(r, ko):
    """번호식 본문에 적혀 있던 서술형 저자 표기"""
    a = r["authors"]
    if len(a) == 1:
        return [a[0]]
    if len(a) == 2:
        return [f"{a[0]}과 {a[1]}", f"{a[0]}와 {a[1]}"] if ko else [f"{a[0]} and {a[1]}"]
    return [f"{a[0]} 등", f"{a[0]} et al."] if ko else [f"{a[0]} et al."]


def parenthetical(nums):
    items = sorted((by[n] for n in nums), key=lambda r: r["order"])      # 참고문헌 목록의 순서를 따른다
    out, last = [], None
    for r in items:
        if r["label"] == last:
            out[-1] += f", {r['cy']}"
        else:
            out.append(f"{r['label']}, {r['cy']}")
        last = r["label"]
    return "(" + "; ".join(out) + ")"


LOG = []
RELABEL = []


def convert(text, ko, where):
    def f(m):
        nums = [int(x) for x in m.group(1).replace(" ", "").split(",")]
        pre = text[:m.start()]
        first = by[nums[0]]
        hit = next((lab for lab in old_narr_labels(first, ko) if pre.endswith(lab)), None)
        if hit:
            if any(by[n]["label"] != first["label"] for n in nums):
                raise SystemExit(f"⚠️ 서술형 인용에 서로 다른 저자의 문헌이 묶여 있다({where}): …{pre[-40:]}{m.group()}")
            new = ("" if ko else " ") + "(" + ", ".join(by[n]["cy"] for n in nums) + ")"
            kind = "서술형"
            want = label_of(first, first["k"], "ko" if ko else "en")
            if want and want != hit:                      # 이름을 늘려 적어야 하는 문헌 — 앞의 저자 표기도 바꾼다
                RELABEL.append((where, ko, hit, want, m.start()))
        else:
            new = ("" if ko else " ") + parenthetical(nums)
            kind = "괄호형"
        LOG.append((where, "KO" if ko else "EN", kind, nums, (pre[-38:] + "⟦" + new.strip() + "⟧" + text[m.end():m.end() + 14]).replace("\n", " ")))
        return new
    RELABEL.clear()
    out = TOK.sub(f, text)
    for where_, ko_, hit, want, _ in RELABEL:             # 단위 안에서 그 저자 표기가 인용 표지 바로 앞에 한 번 있어야 한다
        pat = re.compile(re.escape(hit) + r"(?=\s?\((?:19|20)\d\d[a-z]?(?:, (?:19|20)\d\d[a-z]?)*\))")
        if not pat.search(out):                          # 같은 단위에서 같은 표기를 이미 바꿨다
            assert want in out, (where_, hit)
            continue
        out = pat.sub(want, out)
        LOG.append((where_, "KO" if ko_ else "EN", "라벨 교체", [], f"{hit} → {want}"))
    return out


ko = open(KO_SRC, encoding="utf-8").read()
head, _, tail = ko.partition("## References")
lines = head.split("\n")
for i, ln in enumerate(lines):
    if TOK.search(ln):
        lines[i] = convert(ln, True, f"U{i + 1:04d}")
# Table 2 의 연구 표기도 본문 인용과 같게: 같은 해의 Aletta 문헌이 둘이라 이름을 늘려 적는다(Fig. 4 숲 그림의 라벨도 같게 — make_figures.py)
TBL_OLD, TBL_NEW = "| Aletta et al. (2016) |", "| Aletta, Lepore, et al. (2016) |"
assert sum(l.count(TBL_OLD) for l in lines) == 1
lines = [l.replace(TBL_OLD, TBL_NEW) for l in lines]
# Crossref 레코드의 저자 표기를 게재본 byline 에 맞춘다(독립 검수에서 지적 — 머리글자 누락·움라우트 누락·이름 순서 뒤바뀜)
REF_PATCH = [("Miedema, H. M., & Oudshoorn, C. G. (2001)", "Miedema, H. M. E., & Oudshoorn, C. G. M. (2001)"),
             ("Rucker, G.,", "Rücker, G.,"), ("Brown, L. A.,", "Brown, A. L.,")]
for r in ordered:
    for x, y in REF_PATCH:
        r["apa"] = r["apa"].replace(x, y)
assert sum(any(y in r["apa"] for r in ordered) for _, y in REF_PATCH) == len(REF_PATCH)
# 변환 뒤 한글 다듬기: ① 명사와 조사 사이에 낀 두 건짜리 인용을 절 끝으로 ② 같은 보행자 자료를 쓴 두 편을 모두 인용
#   (fulltext/deviation_log.md: CT0126 ↔ CT0322 = 같은 Cáceres 보행자 105명 자료 — 번호식 판에는 한 편만 달려 있었다)
POST_KO = [("U0109", "그 뒤를 광장과 캠퍼스(Bishop & Marshall, 2014; Lin et al., 2025)가 이었으며,", "그 뒤를 광장과 캠퍼스가 이었으며(Bishop & Marshall, 2014; Lin et al., 2025),"),
           ("U0343", "같은 보행자 자료를 분석한 두 편(Montes González et al., 2023)", "같은 보행자 자료를 분석한 두 편(Barrigón Morillas et al., 2024; Montes González et al., 2023)")]
for uid, old, new in POST_KO:
    k = int(uid[1:]) - 1
    assert lines[k].count(old) == 1, (uid, old[:30])
    lines[k] = lines[k].replace(old, new)
ref_lines = [("\\*" if (MARK_INCLUDED and r["included"]) else "") + r["apa"] for r in ordered]
rest = tail.split("\n---", 1)
new_tail = "\n\n" + (NOTE + "\n\n" if MARK_INCLUDED else "") + "\n\n".join(ref_lines) + "\n" + ("\n---" + rest[1] if len(rest) > 1 else "")
# 변환 뒤에 정본에 직접 넣은 수정도 여기 적어 둔다 — --force 로 다시 변환해도 같은 정본이 나오게
POST_TEXT = [  # 2026-09-20 사용자 승인: Ethics 문장을 체계적 문헌고찰에 맞는 문구로(이전 문구는 2차 자료 분석용)
    ("This study analysed only publicly available, aggregated and de-identified data and did not involve human participants directly; "
     "institutional review board approval was therefore not required.",
     "This systematic review analysed only published studies and did not involve human participants or personal data; "
     "ethical approval was therefore not required."),
]
_ko_out = "\n".join(lines) + "## References" + new_tail
for _old, _new in POST_TEXT:
    assert _ko_out.count(_old) == 1, _old[:40]
    _ko_out = _ko_out.replace(_old, _new)
open(KO_DST, "w", encoding="utf-8", newline="").write(_ko_out)

en = json.load(open(EN_SRC, encoding="utf-8"))
for u in en:
    if TOK.search(u["en"]):
        u["en"] = convert(u["en"], False, u["id"])
# 변환 뒤 영문 다듬기: 서술형 인용의 연도 괄호와 통계 괄호가 맞붙는 곳(APA 는 괄호를 잇대어 쓰지 않는다)
POST_EN = [("U0180", "only without Moser (1988) (*g* = +0.80", "only when Moser (1988) was left out (*g* = +0.80"),
           # 이름을 늘려 적은 서술형 인용이 앞의 나열과 이어 읽히지 않게 절을 쌍반점으로 끊는다
           ("U0043", "pleasantness and eventfulness, Aletta, Kang, and Axelsson (2016) set out the predictors of such appraisals, and Kang et al.",
            "pleasantness and eventfulness; Aletta, Kang, and Axelsson (2016) set out the predictors of such appraisals; and Kang et al."),
           ("U0343", "two of the same pedestrian data (Montes González et al., 2023)",
            "two of the same pedestrian data (Barrigón Morillas et al., 2024; Montes González et al., 2023)")]
for uid, old, new in POST_EN:
    u = next(x for x in en if x["id"] == uid)
    assert u["en"].count(old) == 1, (uid, old)
    u["en"] = u["en"].replace(old, new)
json.dump(en, open(EN_DST, "w", encoding="utf-8"), ensure_ascii=False, indent=1)

# ── 3. 검토용 기록: 단위별로 한·영 인용을 나란히 ──
per = collections.defaultdict(lambda: {"KO": [], "EN": []})
for where, lang, kind, nums, ctx in LOG:
    per[where][lang].append((kind, nums, ctx))
bad = []
with open(os.path.join(HERE, "conversion_log.md"), "w", encoding="utf-8") as f:
    f.write("# APA 변환 기록 — 단위별 한·영 인용 대조\n\n")
    for where in sorted(per, key=lambda x: int(x[1:])):
        k, e = per[where]["KO"], per[where]["EN"]
        f.write(f"## {where}\n")
        for kind, nums, ctx in k:
            f.write(f"- KO {kind} {nums}: {ctx}\n")
        for kind, nums, ctx in e:
            f.write(f"- EN {kind} {nums}: {ctx}\n")
        if sorted(map(tuple, (n for _, n, _ in k))) != sorted(map(tuple, (n for _, n, _ in e))):
            bad.append((where, "묶음 구성이 다르다"))
        if sorted(kd for kd, _, _ in k) != sorted(kd for kd, _, _ in e):
            bad.append((where, f"서술형/괄호형 판정이 다르다 — KO {[kd for kd, _, _ in k]} · EN {[kd for kd, _, _ in e]}"))
        f.write("\n")
n_ko = sum(1 for x in LOG if x[1] == "KO"); n_en = len(LOG) - n_ko
print(f"[본문 인용] 한글 {n_ko}곳 · 영문 {n_en}곳 · 서술형 KO {sum(1 for x in LOG if x[1] == 'KO' and x[2] == '서술형')} / EN {sum(1 for x in LOG if x[1] == 'EN' and x[2] == '서술형')}")
for b in bad:
    print("  ⚠️", *b)
cited = {n for x in LOG for n in x[3]}
# 번호 1001 이상 = Table 2 의 연구 표기로만 인용되는 서지 — 표 안에 "라벨 (연도)" 가 실제로 있는지 본다
_tab = chr(10).join(l for l in lines if l.startswith("|"))
for r in refs:
    if r["num"] > 1000:
        want = f"| {r['label']} ({r['cy']})"
        assert want in _tab, f"Table 2 에 '{want}' 표기가 없다"
        cited.add(r["num"])
print(f"[참고문헌] {len(ordered)}건 알파벳순 · 별표 {sum(r['included'] for r in ordered) if MARK_INCLUDED else 0}건(포함 연구 {sum(r['included'] for r in ordered)}건) · 본문에서 인용되지 않은 서지 {sorted(set(by) - cited)}")
open(_MARK, "w").write(_sha(KO_DST, EN_DST))
