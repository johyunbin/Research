# -*- coding: utf-8 -*-
"""
Paper32 — 투고 폴더 마무리 (2026-09-20)

① Title Page 의 선언 문장 전부(CRediT · 이해상충 · Funding · Ethics · Data availability · AI 선언)를 영문 정본(Manuscript_EN.md 선언부)과 같게 맞춘다 — 서식은 그대로, 글자만.
② 심사자에게 가는 파일의 문서 속성에서 작성자·마지막 수정자를 지운다(이중 익명 심사):
   01_Highlights · 03_Abstract · 04_Manuscript_without author details · 05_Supplementary_material.
   커버레터와 Title Page 는 저자 정보를 담는 파일이라 그대로 둔다.
   ※ 이 파일들을 Word 에서 다시 저장하면 속성이 되살아난다 — 그때는 이 스크립트를 다시 돌린다.
③ 익명 원고에 저자를 드러내는 문자열이 남아 있는지 본다.
사용: python finalize_submission_folder.py [투고 폴더 이름]
"""
import os, re, sys
from docx import Document

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.join(BASE, "..", "01_논문작업")
SUB = os.path.join(WORK, sys.argv[1] if len(sys.argv) > 1 else "260921_LUP_투고")
ANON_FILES = ["01_Highlights.docx", "03_Abstract.docx", "04_Manuscript_without author details.docx", "05_Supplementary_material.docx"]
IDENTIFYING = re.compile(r"Hyun In|Jo, H|Hanyang|best2012|osf\.io|조현", re.I)

# ① Title Page 의 선언 문장(Ethics · Data availability)을 영문 정본과 같게 — 서식은 그대로, 글자만
md = open(os.path.join(WORK, "Manuscript_EN.md"), encoding="utf-8").read().splitlines()
tp = os.path.join(SUB, "02_Title Page.docx")
d = Document(tp)
ps = d.paragraphs
dirty = False
heads = [l.strip()[2:-2] for l in md[md.index("## Declarations"):md.index("## References")] if l.strip().startswith("**") and l.strip().endswith("**")]
for head in heads:                                   # 선언부의 모든 절(CRediT · 이해상충 · Funding · Ethics · Data availability · AI 선언)
    k = md.index(f"**{head}**")
    want = next(l for l in md[k + 1:] if l.strip()).strip()
    i = next(n for n, p in enumerate(ps) if p.text.strip() == head)
    body = next(p for p in ps[i + 1:] if p.text.strip())
    if body.text.strip() != want:
        runs = body.runs
        runs[0].text = want
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
        dirty = True
        print(f"[Title Page] {head} 문장 교체: {want[:110]}…")
    else:
        print(f"[Title Page] {head} 문장은 이미 정본과 같다")
if dirty:
    d.save(tp)

# ② 문서 속성
for name in ANON_FILES:
    path = os.path.join(SUB, name)
    d = Document(path)
    cp = d.core_properties
    before = (cp.author, cp.last_modified_by)
    if not before[0] and not before[1]:                  # 이미 비어 있으면 다시 저장하지 않는다(내용은 같고 파일 바이트만 바뀐다)
        print(f"[속성] {name}: 이미 비어 있음")
        continue
    cp.author, cp.last_modified_by = "", ""
    d.save(path)
    print(f"[속성] {name}: 작성자 '{before[0]}' · 마지막 수정자 '{before[1]}' → 비움")

# ③ 익명 원고 점검
for name in ANON_FILES[1:3]:
    d = Document(os.path.join(SUB, name))
    texts = [p.text for p in d.paragraphs] + [c.text for t in d.tables for r in t.rows for c in r.cells]
    hits = sorted({m.group() for t in texts for m in IDENTIFYING.finditer(t)})
    print(f"[익명 점검] {name}: " + ("저자를 드러내는 문자열 없음" if not hits else f"⚠️ {hits}"))
