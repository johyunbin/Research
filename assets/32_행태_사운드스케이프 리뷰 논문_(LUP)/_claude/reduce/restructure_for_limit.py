# -*- coding: utf-8 -*-
"""
Paper32 — 분량 절감 1단계(구조 이동, 2026-09-19 사용자 결정: 10,000단어 엄수)

① 전체판 보관: 01_논문작업/old/Manuscript_{KO,EN}_full_20260919.md · translation/full_version/
② 부록 A·B·C + 편차 전체 목록 → 보충자료 docx (S5 검색식 · S6 포함 연구 특성+서지 113건 · S7 레버–연구 · S8 프로토콜 편차 전문)
   - 포함 연구 서지는 보충자료 안에서 [S1]…[S113] 로 따로 번호를 매긴다(본문 참고문헌은 본문 인용분만 남긴다).
③ 정본(KO)에서 부록 A·B·C 제거, 표 주석의 "Appendix B/C" → "Supplementary Material S6/S7"
   (본문 문단의 부록 언급은 2단계 축약에서 고친다. 참고문헌 재번호는 축약 뒤 insert_citations.py 로.)
"""
import os, re, sys, json, glob, shutil, datetime
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.section import WD_ORIENT

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
WORK = os.path.join(BASE, "..", "01_논문작업")
KO, EN = os.path.join(WORK, "Manuscript_KO.md"), os.path.join(WORK, "Manuscript_EN.md")
TR = os.path.join(BASE, "translation")

ko = open(KO, encoding="utf-8").read()
if "## Appendix A" not in ko:
    raise SystemExit("이미 부록이 제거된 정본이다 — 다시 실행하지 않는다")

# ── ① 보관 ──
shutil.copy2(KO, os.path.join(WORK, "old", "Manuscript_KO_full_20260919.md"))
shutil.copy2(EN, os.path.join(WORK, "old", "Manuscript_EN_full_20260919.md"))
fv = os.path.join(TR, "full_version"); os.makedirs(fv, exist_ok=True)
for p in glob.glob(os.path.join(TR, "en_part_*.json")) + glob.glob(os.path.join(TR, "src_*.json")) + [
        os.path.join(TR, x) for x in ("en_overrides.json", "units_ko.json", "wordcount_en.md")]:
    if os.path.exists(p):
        shutil.copy2(p, os.path.join(fv, os.path.basename(p)))
print("[보관] 전체판 KO·EN md → old/ · 번역 단위 → translation/full_version/")

# ── ② 보충자료 ──
refs = {int(m.group(1)): m.group(2).strip() for m in re.finditer(r"^\[(\d+)\] (.+)$", ko.split("## References")[1].split("## Appendix A")[0], re.M)}
appA = ko.split("## Appendix A. Search strategies")[1].split("<<LANDSCAPE>>")[0]
appB = ko.split("## Appendix B. Characteristics of included studies")[1].split("## Appendix C")[0]
appC = ko.split("## Appendix C. Studies contributing to each planning lever")[1]


def table_rows(block):
    rows = [l for l in block.split("\n") if l.strip().startswith("|")]
    return [[c.strip() for c in r.strip().strip("|").split("|")] for r in rows if not re.match(r"^\|[-| ]+\|$", r.strip())]


tb, tc = table_rows(appB), table_rows(appC)
assert tb[0][:2] == ["Study", "Ref."] and len(tb) - 1 == 113, (tb[0], len(tb))
nums = [int(re.search(r"\[(\d+)\]", r[1]).group(1)) for r in tb[1:]]
assert len(set(nums)) == 113
order = sorted(set(nums), key=lambda n: refs[n].lower())
smap = {n: i + 1 for i, n in enumerate(order)}                     # 본문 번호 → S 번호
S = lambda txt: re.sub(r"\[(\d+)\]", lambda m: f"[S{smap[int(m.group(1))]}]", txt)

en_units = {}
for p in sorted(glob.glob(os.path.join(TR, "en_part_*.json"))):
    for r in json.load(open(p, encoding="utf-8")):
        en_units[r["id"]] = r["en"]
en_units.update(json.load(open(os.path.join(TR, "en_overrides.json"), encoding="utf-8")))
units = json.load(open(os.path.join(TR, "units_ko.json"), encoding="utf-8"))["units"]
dev = [en_units[u["id"]] for u in units if u["section"].startswith("### 2.9 ")]
assert len(dev) == 2, len(dev)

doc = Document()
st = doc.styles["Normal"]; st.font.name = "Times New Roman"; st.font.size = Pt(11)
sec = doc.sections[0]; sec.orientation = WD_ORIENT.LANDSCAPE
sec.page_width, sec.page_height = sec.page_height, sec.page_width
for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
    setattr(sec, side, Cm(2))


def clean(s):
    return re.sub(r"\*\*|(?<!\\)\*", "", s).replace("\\*", "*").strip()


def add_table(rows, widths=None, size=8.5):
    t = doc.add_table(rows=len(rows), cols=len(rows[0])); t.style = "Table Grid"
    for i, r in enumerate(rows):
        for j, c in enumerate(r):
            cell = t.cell(i, j); cell.text = ""
            run = cell.paragraphs[0].add_run(clean(c)); run.font.size = Pt(size); run.bold = (i == 0)
    if widths:
        for row in t.rows:
            for j, w in enumerate(widths):
                row.cells[j].width = Cm(w)
    doc.add_paragraph()


doc.add_heading("Supplementary Material", 0)
doc.add_paragraph("Soundscape and human behaviour in urban open space: a systematic review with meta-analysis and a bidirectional evidence map")
doc.add_paragraph("S1–S3 are provided as a spreadsheet (effect-size inputs and conversions; reports excluded at full-text assessment; MMAT item-level judgements). "
                  "S4 contains the PRISMA 2020 and PRISMA-S checklists. This file contains S5–S8.")

doc.add_heading("S5. Search strategies", 1)
for para in [p.strip() for p in appA.split("\n") if p.strip()]:
    doc.add_paragraph(clean(para))

doc.add_heading("S6. Characteristics and references of the included studies", 1)
doc.add_paragraph("Table S6. Studies included in the review (n = 113). Ref. = number in the list of references of included studies below.")
add_table([tb[0]] + [[r[0], S(r[1])] + r[2:] for r in tb[1:]], widths=[5.2, 1.5, 3.4, 3.0, 3.4, 5.0, 2.0, 2.0])
note = next((l for l in appB.split("\n") if l.startswith("*Note.*")), "")
doc.add_paragraph(clean(note).replace("Ref. = reference number of the study in the reference list. ", ""))
doc.add_heading("References of included studies", 2)
for n in order:
    doc.add_paragraph(f"[S{smap[n]}] {refs[n]}")

doc.add_heading("S7. Studies contributing to each planning lever", 1)
doc.add_paragraph("Table S7. Included studies assigned to the planning levers in Table 4 (n = 10 levers). Numbers in brackets refer to the references of included studies in S6.")
add_table([tc[0]] + [[r[0], r[1], S(r[2])] for r in tc[1:]], widths=[1.5, 6.0, 18.0])
note = next((l for l in appC.split("\n") if l.startswith("*Note.*")), "")
doc.add_paragraph(clean(note))

doc.add_heading("S8. Deviations from the registered protocol (full list)", 1)
for para in dev:
    doc.add_paragraph(clean(re.sub(r"\[(\d+(?:,\d+)*)\]", "", para)).replace("  ", " "))

ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
out = os.path.join(WORK, "supplementary", f"Supplementary_S5-S8_{ts}.docx")
doc.save(out)
json.dump({str(k): v for k, v in smap.items()}, open(os.path.join(HERE, "included_ref_to_S.json"), "w", encoding="utf-8"), indent=1)
print(f"[보충자료] {os.path.basename(out)} · S6 {len(order)}건 서지 · S7 {len(tc) - 1}행 · S8 {len(dev)}문단")

# ── ③ 정본에서 부록 제거 + 표 주석의 부록 언급 교체 ──
new = ko.split("## Appendix A. Search strategies")[0].rstrip("\n") + "\n"
new = re.sub(r"\n<<PAGEBREAK>>\s*$", "\n", new)
for a, b in (("Appendix B (Table B1)", "Supplementary Material S6 (Table S6)"), ("Appendix C", "Supplementary Material S7")):
    n_tab = sum(1 for l in new.split("\n") if a in l and (l.startswith("*Note.*") or l.startswith("|")))
    new = "\n".join(l.replace(a, b) if (l.startswith("*Note.*") or l.startswith("|")) else l for l in new.split("\n"))
    print(f"   표·주석 '{a}' → '{b}' {n_tab}줄")
open(KO, "w", encoding="utf-8", newline="").write(new)
print(f"[정본] 부록 A·B·C 제거 · {len(ko.split(chr(10)))} → {len(new.split(chr(10)))}줄 (참고문헌 재번호는 축약 뒤)")
