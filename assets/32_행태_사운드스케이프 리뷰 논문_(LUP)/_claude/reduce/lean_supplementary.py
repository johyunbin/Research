# -*- coding: utf-8 -*-
"""
Paper32 — 보충자료 축소 (2026-09-19 사용자 지적: "supplementary 가 너무 과하다 — 예시 리뷰들은 한 파일에 표 몇 개뿐")

남기는 것: 보충자료 한 파일 · Table S1(검색식) · Table S2(포함 연구 113편의 특성과 서지)
빼는 것  : 효과 입력·변환표, 전문 배제 목록, MMAT 문항 판정표, 레버–연구 대응·현장 검증 사양, 편차 전체 목록
           → 제출하지 않고 OSF 프로젝트에만 둔다(Data availability 문장이 이미 가리킨다). 본문의 개별 지목 문장도 지운다.
한글 정본과 영문 단위(translation/en_part_1.json)를 짝으로 고친다. 줄 수는 그대로라 단위 ID 가 바뀌지 않는다.
"""
import os, re, sys, json, glob, shutil, datetime
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.section import WD_ORIENT

sys.stdout.reconfigure(encoding="utf-8")
# ★ 2026-09-20: 일회성 이관 스크립트 — 다시 돌리지 않는다. 보충자료 docx 는 사용자가 Word 에서 서식을 고쳐 덮어쓴 파일이
#   정본이다(3선 표 · Times New Roman 12 pt · 세로 → 가로(Table S2) → 세로 구역 · 서지 내어쓰기). 이 스크립트는 끝에서
#   Supplementary_material_*.docx 를 지우고 새로 만들기 때문에 재실행하면 그 서식이 사라진다.
#   내용이 바뀌면 사용자 파일 안에서 글자만 고친다(python-docx 로 런 텍스트 교체 — 서식 유지).
if "--force" not in sys.argv:
    raise SystemExit("⚠️ 일회성 스크립트 — 보충자료 docx 는 사용자 서식본이 정본이라 다시 만들지 않는다(머리말 참조)")
HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
WORK = os.path.join(BASE, "..", "01_논문작업")
KO_MD = os.path.join(WORK, "Manuscript_KO.md")
EN_PART = os.path.join(BASE, "translation", "en_part_1.json")

KO_EDITS = [
    ("데이터베이스별 검색식은 보충자료 S5에 제시했다.", "데이터베이스별 검색식은 보충자료(Table S1)에 제시했다."),
    (" 효과크기 입력값과 변환 경로는 보충자료 S1에 정리했다.", ""),
    ("전체 편차 기록은 보충자료 S8과 OSF 등록본 갱신 기록(2026년 9월)에 있다.", "전체 편차 기록은 OSF 프로젝트와 등록본 갱신 기록(2026년 9월)에 있다."),
    ("선별 과정은 Fig. 1에 제시했고, 전문 단계에서 배제한 연구와 사유는 보충자료 S2에 정리했다.", "선별 과정은 Fig. 1에 제시했다."),
    ("개별 연구의 특성은 보충자료 S6(Table S6)에 제시했다.", "개별 연구의 특성과 서지는 보충자료(Table S2)에 제시했다."),
    (" 연구별 판정표는 보충자료 S3에 제시했다.", ""),
    ("정리한 것이며, 각 레버에 기여한 연구의 목록은 보충자료 S7에 있다.", "정리한 것이다."),
    # 표 주석(영문 줄 — 영문본은 조립 때 그대로 따라온다)
    ("follow the study-level categories in Supplementary Material S6;", "follow the study-level categories in Supplementary Table S2;"),
    (" Lever–study assignments and a local test specification for each lever are given in Supplementary Material S7.", ""),
]
EN_EDITS = [
    ("is given in Supplementary Material S5.", "is given in Supplementary Table S1."),
    (" Effect-size inputs and conversions are set out in Supplementary Material S1.", ""),
    ("The full record of deviations is given in Supplementary Material S8 and in the OSF registration update log (September 2026).",
     "The full record of deviations is available in the OSF project and in the OSF registration update log (September 2026)."),
    (", and the studies excluded at the full-text stage are listed with reasons in Supplementary Material S2.", "."),
    ("and those of the individual studies in Supplementary Material S6 (Table S6).", "and those of the individual studies, with their references, in Supplementary Table S2."),
    ("; the ratings for each study are given in Supplementary Material S3.", "."),
    (", and the studies contributing to each lever are listed in Supplementary Material S7.", "."),
]

t = open(KO_MD, encoding="utf-8").read()
for a, b in KO_EDITS:
    assert t.count(a) == 1, (t.count(a), a[:40]); t = t.replace(a, b)
assert not re.search(r"보충자료 S\d|Supplementary Material S\d", t), "정본에 옛 보충자료 번호가 남았다"
open(KO_MD, "w", encoding="utf-8", newline="").write(t)
d = json.load(open(EN_PART, encoding="utf-8"))
joined = "\n".join(x["en"] for x in d)
for a, b in EN_EDITS:
    assert joined.count(a) == 1, (joined.count(a), a[:50])
    for x in d:
        if a in x["en"]:
            x["en"] = x["en"].replace(a, b)
assert not any(re.search(r"Supplementary Material S\d", x["en"]) for x in d)
json.dump(d, open(EN_PART, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(f"[본문] 보충자료 언급 정리 — 한글 {len(KO_EDITS)}곳 · 영문 {len(EN_EDITS)}곳 (남은 언급: Table S1 검색식 · Table S2 포함 연구)")

# ── 보충자료 한 파일 ──
full = open(os.path.join(WORK, "old", "Manuscript_KO_full_20260919.md"), encoding="utf-8").read()
refs = {int(m.group(1)): m.group(2).strip() for m in re.finditer(r"^\[(\d+)\] (.+)$", full.split("## References")[1].split("## Appendix A")[0], re.M)}
appA = full.split("## Appendix A. Search strategies")[1].split("<<LANDSCAPE>>")[0]
appB = full.split("## Appendix B. Characteristics of included studies")[1].split("## Appendix C")[0]
rows = [[c.strip() for c in r.strip().strip("|").split("|")] for r in appB.split("\n")
        if r.strip().startswith("|") and not re.match(r"^\|[-| ]+\|$", r.strip())]
nums = [int(re.search(r"\[(\d+)\]", r[1]).group(1)) for r in rows[1:]]
order = sorted(set(nums), key=lambda n: refs[n].lower()); assert len(order) == 113
smap = {n: i + 1 for i, n in enumerate(order)}
clean = lambda s: re.sub(r"\*\*|(?<!\\)\*", "", s).replace("\\*", "*").strip()

# 검색식: "라벨(한 줄)" 다음 줄이 검색식
paras = [clean(p) for p in appA.split("\n") if p.strip()]
intro = paras[0]
strat = [(paras[i], paras[i + 1]) for i in range(1, len(paras) - 1, 2)]
assert len(strat) == 4, [s[0][:30] for s in strat]

doc = Document()
st = doc.styles["Normal"]; st.font.name = "Times New Roman"; st.font.size = Pt(11)
sec = doc.sections[0]; sec.orientation = WD_ORIENT.LANDSCAPE
sec.page_width, sec.page_height = sec.page_height, sec.page_width
for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
    setattr(sec, side, Cm(2))


def add_table(data, widths, size=8.5):
    tb = doc.add_table(rows=len(data), cols=len(data[0])); tb.style = "Table Grid"
    for i, r in enumerate(data):
        for j, c in enumerate(r):
            cell = tb.cell(i, j); cell.text = ""
            run = cell.paragraphs[0].add_run(clean(c)); run.font.size = Pt(size); run.bold = (i == 0)
    for row in tb.rows:
        for j, w in enumerate(widths):
            row.cells[j].width = Cm(w)
    doc.add_paragraph()


doc.add_heading("Supplementary material", 0)
doc.add_paragraph("Soundscape and human behaviour in urban open space: a systematic review with meta-analysis and a bidirectional evidence map")
doc.add_paragraph("Table S1. Search strategies. " + intro)
add_table([["Source and limits", "Search string"]] + [[a.rstrip(":"), b] for a, b in strat], [6.0, 19.5])
doc.add_paragraph("Table S2. Characteristics of the studies included in the review (n = 113). Ref. = number in the list of references of included studies below.")
add_table([rows[0]] + [[r[0], f"[S{smap[int(re.search(r'[[](\d+)[]]', r[1]).group(1))]}]"] + r[2:] for r in rows[1:]],
          [5.2, 1.5, 3.4, 3.0, 3.4, 5.0, 2.0, 2.0])
note = next((l for l in appB.split("\n") if l.startswith("*Note.*")), "")
doc.add_paragraph(clean(note).replace("Ref. = reference number of the study in the reference list. ", ""))
doc.add_heading("References of included studies", 1)
for n in order:
    doc.add_paragraph(f"[S{smap[n]}] {refs[n]}")

sup = os.path.join(WORK, "supplementary")
osf = os.path.join(BASE, "osf_package"); os.makedirs(osf, exist_ok=True)
for p in glob.glob(os.path.join(sup, "Supplementary_S1-S3_*.xlsx")):
    shutil.move(p, os.path.join(osf, os.path.basename(p).replace("Supplementary_S1-S3", "effect_inputs_exclusions_mmat_items")))
for p in glob.glob(os.path.join(sup, "Supplementary_S5-S8_*.docx")) + glob.glob(os.path.join(sup, "Supplementary_material_*.docx")):
    os.remove(p)
ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
out = os.path.join(sup, f"Supplementary_material_{ts}.docx")
doc.save(out)
print(f"[보충자료] {os.path.basename(out)} = Table S1(검색식 {len(strat)}행) + Table S2(포함 연구 {len(rows) - 1}편 · 서지 {len(order)}건)")
print(f"[이동] 효과 입력·배제 목록·MMAT 문항표 xlsx → _claude/osf_package/ (OSF 업로드용, 제출하지 않음)")
