# -*- coding: utf-8 -*-
"""
Paper32 — 서식 템플릿 갱신 2차 (2026-09-20)

사용자가 빌드본 Manuscript_KO_20260920_ver5.docx 에서 Table 2·3 을 직접 고쳤다("이거 사용하도록 해").
  · Table 2: 글꼴 11 pt 로 복귀 + 자간 −0.4 pt(w:spacing −8), 셀 정렬 지정 없음, 주석 11 pt,
             구역 나눔 문단 간격은 스타일 기본값 — Word 실측 한 쪽 유지(주석 끝 504.9 / 한계 523.5 pt)
  · Table 3: 자간 −0.4 pt + 열 폭 3697/322/1903/1274/1232/708
두 표는 빌더가 템플릿 견본으로 만든 것이라 행 종류(머리글·그룹 제목·그룹 첫/끝 행·표 끝 행)를 모두 갖고 있다.
그래서 템플릿의 같은 표를 사용자 표로 통째로 바꾸고, 주석·구역 나눔 문단의 서식도 사용자 값으로 맞춘다.

  templates/Manuscript_KO_format_20260920_ver1.docx → templates/Manuscript_KO_format_20260920_ver2.docx
"""
import os, sys
from copy import deepcopy
from docx import Document
from docx.oxml.ns import qn

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE, "templates", "Manuscript_KO_format_20260920_ver1.docx")
DST = os.path.join(BASE, "templates", "Manuscript_KO_format_20260920_ver2.docx")
MS = os.path.join(BASE, "..", "01_논문작업")
USER_NAME = "Manuscript_KO_20260920_ver5.docx"            # 사용자가 Table 2·3 을 고친 빌드본(재빌드 뒤에는 old/ 에 있다)
HEADS = {"Table 2": "StudyCountry", "Table 3": "Analysisk"}
NOISE = ("w:lastRenderedPageBreak", "w:proofErr", "w:bookmarkStart", "w:bookmarkEnd")


def text(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def find_table(body, head):
    return next(t for t in body.iter(qn("w:tbl")) if text(t.find(qn("w:tr"))).startswith(head))


def user_docx():
    for p in (os.path.join(MS, USER_NAME), os.path.join(MS, "old", USER_NAME)):
        if os.path.exists(p):
            return p
    raise SystemExit(f"⚠️ 사용자 편집본을 찾지 못했다: {USER_NAME}")


def plain_rpr(note):
    """주석 문단에서 기울임이 아닌 런의 서식"""
    for r in note.findall(qn("w:r")):
        rpr = r.find(qn("w:rPr"))
        if rpr is not None and rpr.find(qn("w:i")) is None:
            return rpr
    raise SystemExit("⚠️ 주석 문단에서 기준 런 서식을 찾지 못했다")


src = user_docx()
usr = Document(src).element.body
tpl = Document(SRC)
body = tpl.element.body
print("[입력]", os.path.relpath(src, BASE))

for label, head in HEADS.items():
    u_tbl, t_tbl = find_table(usr, head), find_table(body, head)
    assert "-8" in {s.get(qn("w:val")) for s in u_tbl.iter(qn("w:spacing")) if s.getparent().tag == qn("w:rPr")}, \
        f"{label}: 입력 파일에 사용자 자간 설정이 없다 — 사용자 편집본이 맞는지 확인"
    new = deepcopy(u_tbl)
    for tag in NOISE:
        for el in list(new.iter(qn(tag))):
            el.getparent().remove(el)
    t_tbl.addprevious(new)
    body.remove(t_tbl)
    # 주석 문단: 런 서식(글꼴 크기)을 사용자 값으로
    u_note, t_note = u_tbl.getnext(), new.getnext()
    assert text(u_note).strip().startswith("Note.") and text(t_note).strip().startswith("Note.")
    u_rpr = plain_rpr(u_note)
    for r in t_note.findall(qn("w:r")):
        rpr = r.find(qn("w:rPr"))
        italic = rpr is not None and rpr.find(qn("w:i")) is not None
        if rpr is not None:
            r.remove(rpr)
        nr = deepcopy(u_rpr)
        if italic:
            nr.insert(0, nr.makeelement(qn("w:i"), {}))
        r.insert(0, nr)
    # 구역 나눔 문단(가로 표): 문단 간격을 사용자 값으로 — 구역 설정(sectPr)은 그대로 둔다
    u_sect, t_sect = u_note.getnext(), t_note.getnext()
    if u_sect.find(".//" + qn("w:sectPr")) is not None and t_sect.find(".//" + qn("w:sectPr")) is not None:
        u_sp, t_sp = u_sect.find(qn("w:pPr") + "/" + qn("w:spacing")), t_sect.find(qn("w:pPr") + "/" + qn("w:spacing"))
        t_sp.addprevious(deepcopy(u_sp)); t_sp.getparent().remove(t_sp)
        u_mar, t_mar = u_sect.find(".//" + qn("w:pgMar")), t_sect.find(".//" + qn("w:pgMar"))
        assert dict(u_mar.attrib) == dict(t_mar.attrib), f"{label}: 구역 여백이 사용자 값과 다르다"
    grid = [g.get(qn("w:w")) for g in new.find(qn("w:tblGrid"))]
    sizes = sorted({z.get(qn("w:val")) for z in new.iter(qn("w:sz"))})
    print(f"[{label}] 사용자 표로 교체 — 행 {len(new.findall(qn('w:tr')))} · 열 폭 {grid} · 글꼴(반포인트) {sizes} · 자간 −0.4 pt")

tpl.save(DST)
print("[저장]", os.path.relpath(DST, BASE))
