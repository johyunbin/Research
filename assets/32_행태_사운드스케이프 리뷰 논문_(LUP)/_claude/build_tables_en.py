# -*- coding: utf-8 -*-
"""
Paper32 — 원고 본문용 Table 1·Table 3 영문 생성
본문이 두 표를 인용하는데 실물이 없었다(독립 점검에서 발견).
Table 1 = 연구 특성 요약(전건 목록은 S11) · Table 3 = 계획 레버 10개
출력: fulltext/table1_en.md · table3_en.md
"""
import sys, os, csv, re
from collections import Counter

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
FT = os.path.join(BASE, "fulltext")
sys.path.insert(0, BASE)
from make_fig7_geo_time import norm_countries


def rd(p):
    return list(csv.DictReader(open(os.path.join(FT, p), encoding="utf-8-sig")))


def wrap(s, n=118):
    return re.sub(r"\s+", " ", (s or "")).strip()[:n]


def table1():
    ext = rd("corpus_v4_extraction.csv")
    verd = {r["uid"]: r["final_verdict"] for r in rd("corpus_v4_verdicts.csv")}
    qual = {r["uid"]: r["quality_tier"] for r in rd("quality_v2.csv")}
    t1 = {r["uid"]: r for r in rd("table1_v2.csv")}
    inc = [r for r in ext if verd.get(r["uid"]) == "FINAL_INCLUDE"]
    N = len(inc)

    DES = [("Field or natural experiment", r"^field[\s-]?experiment|^natural[\s-]?experiment"),
           ("Laboratory / VR experiment", r"^lab|^vr\b|virtual"),
           ("Mixed observation + survey", r"^mixed"),
           ("Survey", r"^survey|^questionnaire"),
           ("Field observation", r"^field[\s-]?observation|^observation"),
           ("Sensor / big data", r"^sensor|^big[\s-]?data")]
    SET = [("Street", r"street|road|sidewalk|pavement"), ("Park", r"park|garden|green space"),
           ("Square / plaza", r"square|plaza|piazza"), ("Campus", r"campus|university|school"),
           ("Residential open space", r"residential|neighbourhood|neighborhood|housing"),
           ("Waterfront", r"waterfront|river|lake|coast|harbour|harbor")]

    def bucket(v, pats, head=False):
        s = (v or "").lower()
        if head:
            s = s.split("(")[0].strip()
        return [nm for nm, p in pats if re.search(p, s)]

    # ★ 2026-09-18 최종 검토 1b: 설계·세팅 집계를 부록 B(build_appendix.py)와 같은 원천인 table1_v2.csv 의
    #   코딩값으로 통일한다(9/17 검토 §4 #1·#2 — 원문 자유서술에 정규식을 돌린 옛 집계는 부록 B 와 다른 체계였다).
    #   Table 1 은 부록 B 의 설계 범주를 묶어 보여 준다: field experiment + quasi-experiment → 현장·자연실험,
    #   observational(센서·빅데이터 포함) → 현장 관찰. 세팅은 부록 B 와 같은 단일 범주(복수 세팅 = Mixed / multiple).
    DES_MAP = {"field experiment": "Field or natural experiment", "quasi-experiment": "Field or natural experiment",
               "lab experiment": "Laboratory / VR experiment", "mixed": "Mixed methods (observation + survey)",
               "survey": "Survey", "observational": "Field observation (incl. sensor / big data)",
               "qualitative": "Qualitative", "NR": "Not reported"}
    SET_MAP = {"street": "Street", "park": "Park", "square": "Square / plaza", "campus": "Campus",
               "residential": "Residential open space", "waterfront": "Waterfront", "recreation": "Recreation area",
               "lab(outdoor scene)": "Laboratory (outdoor scene)", "mixed": "Mixed / multiple settings"}
    des, setc, ctry, per, gen, dirn = Counter(), Counter(), Counter(), Counter(), Counter(), Counter()
    q = Counter()
    for r in inc:
        row = t1.get(r["uid"])
        if not row:
            sys.exit(f"table1_v2.csv 에 {r['uid']} 없음")
        if row["design"] not in DES_MAP or row["setting"] not in SET_MAP:
            sys.exit(f"Table 1 분류 어휘 밖: {r['uid']} design={row['design']!r} setting={row['setting']!r}")
        des[DES_MAP[row["design"]]] += 1
        setc[SET_MAP[row["setting"]]] += 1
        cs = norm_countries(r["country"])
        for c in (cs or ["Not reported"]):
            ctry[c] += 1
        try:
            y = int(r["year"])
            per["≤2009" if y < 2010 else ("2010–2019" if y < 2020 else "2020–2026")] += 1
        except (TypeError, ValueError):
            pass
        for g in {x.strip() for x in (t1.get(r["uid"], {}).get("measure_gen", "") or "").split(";")}:
            if g in ("G1", "G2", "G3"):
                gen[g] += 1
        dirn[(r["direction"] or "").strip()] += 1
        q[qual.get(r["uid"], "?")] += 1

    def blk(title, counter, order=None, note=""):
        keys = order or [k for k, _ in counter.most_common()]
        out = [f"| **{title}**{note} | | |\n"]
        for k in keys:
            if counter[k]:
                out.append(f"| {k} | {counter[k]} | {counter[k]/N*100:.0f}% |\n")
        return out

    L = [f"**Table 1.** Characteristics of the {N} included studies. Percentages are of {N} studies; "
         "categories marked † allow a study to appear more than once. The full study-level listing "
         "(identifier, route, year, journal, title, country, setting, design, sample, exposure, "
         "behavioural domain, measurement generation, direction, quality) is Supplementary S11.\n\n",
         "| Characteristic | Studies | % |\n|---|---|---|\n"]
    L += blk("Publication period", per, ["≤2009", "2010–2019", "2020–2026"])
    L += blk("Study design", des)
    L += blk("Setting", setc)   # 2026-09-18: 단일 범주 집계(부록 B 와 동일) — † 아님
    top = [k for k, v in ctry.most_common(8)]
    L += blk("Country", ctry, top, note=" †")
    L.append(f"| Other countries (n = {len(ctry) - len(top)}) | "
             f"{sum(v for k, v in ctry.items() if k not in top)} | — |\n")
    L += blk("Direction of relationship", dirn, ["forward", "reverse", "both"])
    L += blk("Behavioural measurement generation", gen, ["G1", "G2", "G3"], note=" †")
    L.append("| **Methodological quality (MMAT 2018)** | | |\n")
    for k in ("high", "moderate", "low"):
        L.append(f"| {k.capitalize()} | {q[k]} | {q[k]/N*100:.0f}% |\n")
    L.append("\nG1 = self-report; G2 = systematic observation; G3 = sensing, GPS, video or "
             "big-data measurement of behaviour.\n")
    open(os.path.join(FT, "table1_en.md"), "w", encoding="utf-8").write("".join(L))
    print(f"[Table 1] {N}편 · 설계 {len(des)}종 · 국가 {len(ctry)}종 · 품질 {dict(q)}")


# design_matrix_v2.csv 의 mechanism·behaviour_outcome 은 한국어다. 영문 원고용 대응문.
# 원문을 축약·의역하지 않고 같은 내용을 옮긴 것이며, 원본은 S14 에 그대로 남는다.
LEVER_EN = {
    "L1": ("Sound draws attention, pulls people towards the source and slows them, extending stay",
           "Staying (dwell time); space use (approach to source); movement (slower wandering)"),
    "L2": ("Natural sound raises perceived restoration and safety, encouraging talk and lingering",
           "Social interaction; staying (dwell time); vitality of activity"),
    "L3": ("Noise avoidance shifts route and mode choice, moving trips onto quieter alignments",
           "Movement (route choice, mode choice, cycling volume)"),
    "L4": ("Unpleasant machinery noise creates avoidance routes and acceleration, cutting stay and talk",
           "Social interaction; staying; space use (removal of avoidance routes)"),
    "L5": ("A quiet façade or designated zone lowers the psychological barrier to outdoor stay and walking",
           "Activity (walking, exercise, rest); space use; staying"),
    "L6": ("Separating and enclosing noise-generating functions changes the density and interaction of adjacent activity",
           "Space use (crowd density); social interaction (frequency, duration); staying"),
    "L7": ("Human sound and activity attract watching and joining, converting passage into stay",
           "Staying (watching, lingering); social interaction; space use"),
    "L8": ("Directional signal sound directly adjusts crossing trajectory and response timing",
           "Movement (crossing accuracy, detection timing, smoothness of deceleration)"),
    "L9": ("Noise provokes avoidance and speeds passage; natural sound is assumed to reverse it",
           "Movement (walking speed)"),
    "L10": ("Noise interferes with speech, forcing conversation to stop or voices to rise, and "
            "eventually deterring verbal interaction altogether",
            "Social interaction (conversation duration, vocal effort); acceptance of verbal interaction"),
}

CONF_NOTE = {
    "moderate": "Include in a design proposal, with post-occupancy monitoring",
    "low": "Test as a hypothesis; do not write into a standard or guideline",
    "very low": "No prescriptive basis at present",
}


# ★ v2 (2026-09-16 외부 AI 검토 반영): "confidence grading" → "planning evidence strength".
#   GRADE 류 검증된 certainty 체계로 오독되지 않게 명칭을 바꾸고, 행태 결과 문구를
#   "May …" 식 가능성 서술로 낮췄다. 문구는 검토본(Manuscript_KO_20260828_FINAL) 채택.
#   ⚠️ 수치 열(Studies·MMAT mix·Direction·Strength)은 계속 design_matrix_v2.csv 가 정본 —
#      검토본이 바꾼 L10 "high 2 · low 1"·L1 "promotes / mixed" 는 데이터 근거가 없어 기각.
PLAN_EN = {
    "L1": ("Programme music in public space",
           "May increase dwell time and approach to or engagement with the sound source; "
           "evidence for increasing visitor numbers is weaker"),
    "L2": ("Provide or enhance natural sounds (e.g., water, birdsong)",
           "Associated with greater social interaction and staying; independent contributions "
           "of natural sound and competing-noise removal remain unresolved"),
    "L3": ("Provide quieter routes for walking and cycling",
           "May influence route choice and the spatial distribution of movement by allowing "
           "users to avoid noisier alignments"),
    "L4": ("Remove, relocate, or reschedule mechanical and maintenance noise",
           "May reduce avoidance and support staying and social interaction in intended "
           "social spaces"),
    "L5": ("Provide quieter sides or designated quiet zones",
           "May support walking, exercise, rest, and staying where acoustic conditions are "
           "otherwise constraining"),
    "L6": ("Use acoustic zoning and spatial separation of functions",
           "May redistribute crowd density, interaction, and staying across adjacent "
           "activity areas"),
    "L7": ("Programme sound-generating public activities",
           "May convert passage into watching, lingering, and social interaction; evidence "
           "for increasing overall visitor numbers is insufficient"),
    "L8": ("Use auditory guidance and warning signals where appropriate",
           "May modify crossing trajectories, detection timing, and movement responses"),
    "L9": ("Treat natural sound as a potential modifier of pedestrian pace",
           "Existing evidence is insufficient to justify designing specifically to slow "
           "pedestrian movement through natural sound"),
    "L10": ("Use speech-interference considerations when locating social spaces",
            "Lower acoustic interference may support conversational interaction and reduce "
            "vocal effort"),
}
STRENGTH_NOTE = {
    "moderate": "may be included in a design proposal, with post-occupancy monitoring",
    "low": "test as a hypothesis and do not write into a standard or guideline",
    "very low": "no prescriptive basis at present",
}


def table3():
    rows = rd("design_matrix_v2.csv")
    L = ["**Table 4.** Ten evidence-informed planning levers derived from the corpus. Planning "
         "evidence strength is a pragmatic synthesis judgement based on contributing study count, "
         "methodological-quality composition, statistical uncertainty, diversity of settings, and "
         "sensitivity to analytical decisions; it is not a validated certainty-of-evidence "
         "framework such as GRADE. **No lever reaches high strength.** “Mixed” indicates that "
         "contributing studies differ in direction or that the behavioural implication remains "
         "context-dependent. Full study-level evidence and caveats are provided in "
         "Supplementary S14.\n\n",
         "| Lever | Planning action | Behavioural outcome | Evidence direction | Studies | "
         "MMAT mix | Planning evidence strength |\n|---|---|---|---|---|---|---|\n"]
    conf = Counter()
    missing = [r["lever_id"] for r in rows if r["lever_id"] not in PLAN_EN]
    if missing:
        raise SystemExit(f"⚠️ 영문 대응문 없는 레버: {missing} — PLAN_EN 보완 필요")
    for r in rows:
        conf[r["confidence"]] += 1
        action, outc = PLAN_EN[r["lever_id"]]
        mix = r["quality_mix"].replace("mod ", "moderate ")
        L.append(f"| **{r['lever_id']}** | {action} | {outc} | {r['direction']} | "
                 f"{r['n_studies']} | {mix} | **{r['confidence'].capitalize()}** |\n")
    L.append("\n**How to read the strength levels.** "
             + " · ".join(f"*{k.capitalize()}* ({conf[k]}): {v}"
                          for k, v in STRENGTH_NOTE.items() if conf[k])
             + ".\n")
    open(os.path.join(FT, "table3_en.md"), "w", encoding="utf-8").write("".join(L))
    print(f"[Table 4] 레버 {len(rows)}개 · strength {dict(conf)}")


if __name__ == "__main__":
    table1()
    table3()
    print("[저장] fulltext/table1_en.md · table3_en.md")
