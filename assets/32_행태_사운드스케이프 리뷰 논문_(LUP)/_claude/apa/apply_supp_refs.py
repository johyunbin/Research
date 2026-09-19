# -*- coding: utf-8 -*-
"""
Paper32 — 보충자료의 포함 연구 서지 [S1]–[S113] 을 APA 7 로 (2단계: 사용자 서식본 docx 에 글자만 바꿔 넣기)

보충자료 docx 는 사용자가 Word 에서 서식을 고친 파일이 정본이라 다시 만들지 않는다. 서지 문단의 글자만 바꾸고
문단·글자 서식은 그대로 둔다(학술지명·권은 기울임 런으로 나눈다). 번호 [S#] 와 순서는 그대로 — Table S2 의 Ref. 열이 가리킨다.
[S1] 문단은 사용자 서식본에서 바로 앞 제목의 서식(굵게·2줄 간격)을 물려받아 있어 [S2] 의 서식으로 맞춘다.
바꾸기 전 파일은 01_논문작업/old/Supplementary_material_numbered_20260920.docx 로 보관한다.
"""
import os, re, sys, json, glob, shutil
from copy import deepcopy
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.join(HERE, "..", "..", "01_논문작업")
sup = sorted(glob.glob(os.path.join(WORK, "supplementary", "Supplementary_material_*.docx")))[-1]
bak = os.path.join(WORK, "old", "Supplementary_material_numbered_20260920.docx")
refs = {o["s"]: o for o in json.load(open(os.path.join(HERE, "supp_refs_apa.json"), encoding="utf-8"))}
assert len(refs) == 113 and all(o["apa"] for o in refs.values())

import unicodedata


def norm(x):
    return "".join(c for c in unicodedata.normalize("NFKD", x) if not unicodedata.combining(c)).lower()


def sort_key(o):
    """APA 목록 순서: 저자(성·머리글자)를 차례로 비교 → 연도 → 제목"""
    people = re.findall(r"([^,&(]+?), ((?:[A-ZÀ-Ž]\.[ \-]?)+)", o["apa"].split(" (")[0])
    year = re.search(r"[(]([0-9]{4})", o["apa"]).group(1)
    return ([(norm(f.strip()), norm(i)) for f, i in people], year, norm(o["apa"]))


# 번호 다시 매기기: 서지를 APA 순서로 놓고 [S1]… 을 새로 준다(번호식 서지의 문자열 순서와 APA 순서가 다르고,
# 첫 저자 성을 바로잡은 Barrigón Morillas et al. (2024) 이 M 에서 B 로 옮겨 간다). old → new
order = sorted(refs.values(), key=sort_key)
NEW = {o["s"]: k for k, o in enumerate(order, 1)}
RELABEL = {"Morillas et al. (2024)": "Barrigón Morillas et al. (2024)",     # Table S2 의 연구 표기: 첫 저자 성 바로잡음
           # 표기의 연도가 온라인 공개 연도여서 서지의 게재 연도와 달랐던 세 연구 — 서지에 맞춘다
           "Fang et al. (2023)": "Fang et al. (2024)", "Kuldna et al. (2019)": "Kuldna et al. (2020)", "Yang et al. (2021)": "Yang et al. (2022)"}

d = Document(sup)
paras = [p for p in d.paragraphs if re.match(r"^\[S\d+\] ", p.text.strip())]
assert len(paras) == 113, len(paras)
if any("doi:" in p.text for p in paras):
    if not os.path.exists(bak):
        shutil.copy2(sup, bak)
        print("[보관]", os.path.relpath(bak, WORK))
else:
    print("이미 APA 서식이다 — 글자만 다시 맞춘다")

model = next(p for p in paras if p.text.startswith("[S2] "))
m_ppr = deepcopy(model._p.pPr)
m_rpr = deepcopy(next(r._r.rPr for r in model.runs if r.text.strip() and r._r.rPr is not None))
for tag in ("w:i", "w:iCs", "w:b", "w:bCs"):
    for el in m_rpr.findall(qn(tag)):
        m_rpr.remove(el)

already = paras[9].text.startswith("[S10] Barrig")              # 이미 새 번호로 바뀐 파일인가
for k, p in enumerate(paras, 1):
    text = f"[S{k}] {order[k - 1]['apa']}"                       # k 번째 문단 = APA 순서의 k 번째 서지
    el = p._p
    for ch in list(el):
        el.remove(ch)
    el.append(deepcopy(m_ppr))
    for k, seg in enumerate(re.split(r"\*([^*]+)\*", text)):
        if not seg:
            continue
        r = OxmlElement("w:r")
        rpr = deepcopy(m_rpr)
        if k % 2 == 1:                                  # *…* 안 = 기울임
            i = OxmlElement("w:i")
            rpr.insert(list(rpr).index(rpr.find(qn("w:rFonts"))) + 1 if rpr.find(qn("w:rFonts")) is not None else 0, i)
        r.append(rpr)
        t = OxmlElement("w:t")
        t.text = seg
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        r.append(t)
        el.append(r)
# Table S2: Ref. 열의 번호를 새 번호로, 성을 바로잡은 연구의 표기를 바꾸고 그 행을 알파벳 자리로 옮긴다
tbl = d.tables[1]
assert tbl.rows[0].cells[0].text.strip() == "Study" and tbl.rows[0].cells[1].text.strip() == "Ref."


def set_cell(cell, text):
    runs = cell.paragraphs[0].runs
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)


for row in tbl.rows[1:]:                                   # 표기 바로잡기는 언제 돌려도 같은 결과
    if row.cells[0].text.strip() in RELABEL:
        set_cell(row.cells[0], RELABEL[row.cells[0].text.strip()])
if not already:
    for row in tbl.rows[1:]:
        old = int(re.fullmatch(r"\[S(\d+)\]", row.cells[1].text.strip()).group(1))
        set_cell(row.cells[1], f"[S{NEW[old]}]")
        lab = row.cells[0].text.strip()
        if lab in RELABEL:
            set_cell(row.cells[0], RELABEL[lab])
    rows = list(tbl.rows[1:])
    labels = [norm(r.cells[0].text.strip()) for r in rows]
    for r in rows:
        lab = norm(r.cells[0].text.strip())
        if r.cells[0].text.strip() in RELABEL.values():
            after = max((x for x in rows if norm(x.cells[0].text.strip()) < lab and x is not r), key=lambda x: norm(x.cells[0].text.strip()))
            r._tr.getparent().remove(r._tr)
            after._tr.addnext(r._tr)
            print(f"[Table S2] '{r.cells[0].text.strip()}' 행을 '{after.cells[0].text.strip()}' 다음으로 옮김")
    print(f"[Table S2] Ref. 번호 {sum(1 for o, n in NEW.items() if o != n)}건 갱신")
labs = [norm(r.cells[0].text.strip()) for r in tbl.rows[1:]]
assert labs == sorted(labs), "Table S2 의 행이 연구 표기 알파벳순이 아니다"
d.save(sup)
print(f"[저장] {os.path.relpath(sup, WORK)} · 서지 {len(paras)}건 APA 7")
chk = Document(sup)
got = [p.text for p in chk.paragraphs if re.match(r"^\[S\d+\] ", p.text)]
assert len(got) == 113 and all("*" not in g and "doi:" not in g for g in got)
assert [int(re.match(r"^\[S(\d+)\]", g).group(1)) for g in got] == list(range(1, 114))
for sub in glob.glob(os.path.join(WORK, "2*_LUP_투고")):
    dst = os.path.join(sub, "05_Supplementary_material.docx")
    shutil.copy2(sup, dst)
    print("[복사]", os.path.relpath(dst, WORK))
