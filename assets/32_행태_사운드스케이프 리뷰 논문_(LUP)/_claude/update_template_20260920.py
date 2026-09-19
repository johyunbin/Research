# -*- coding: utf-8 -*-
"""
Paper32 — 서식 템플릿 갱신 (2026-09-20)

사용자가 빌드본 Manuscript_KO_20260920_ver3.docx 에서 고친 레이아웃과, Table 2 를 가로 한 쪽에 넣는 설정을
서식 템플릿에 옮긴다. 현행 원고에는 서론 소제목이 없어 사용자 편집본을 그대로 템플릿으로 쓸 수 없으므로
(빌더가 '1.1 …' 견본을 템플릿에서 읽는다) 직전 템플릿을 고쳐 새 판을 만든다.

  templates/Manuscript_KO_format_20260917_ver3.docx → templates/Manuscript_KO_format_20260920_ver1.docx

옮기는 것
  1) 사용자: Keywords 뒤(서론 앞) 쪽 나눔 — 사용자 편집본의 문단을 그대로 복제
  2) 사용자: Table 2 폭 100 %·고정 열 폭, 가로 구역 여백(위·왼쪽 851, 오른쪽·아래 1440 = Table 4 구역과 같은 값)
  3) 한 쪽 맞춤: Table 2 글꼴 10 pt(표·주석), 열 폭 재배분(본문 행이 모두 한 줄 — 6개국 연구 행만 세 줄),
     셀 문단 왼쪽 정렬(다른 표와 같게),
     구역 나눔 문단의 앞뒤 간격 0(빈 가로 쪽이 생기지 않게)
     Word 실측(KO 빌드본): 캡션·표·주석이 20쪽 한 쪽에 들어가고 아래로 약 25 pt 남는다.
"""
import os, sys, glob
from copy import deepcopy
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE, "templates", "Manuscript_KO_format_20260917_ver3.docx")
DST = os.path.join(BASE, "templates", "Manuscript_KO_format_20260920_ver1.docx")
MS = os.path.join(BASE, "..", "01_논문작업")
USER_NAME = "Manuscript_KO_20260920_ver3.docx"            # 사용자가 레이아웃을 고친 빌드본(재빌드 뒤에는 old/ 에 있다)

T2_FONT = 20                                               # 반포인트 = 10 pt
T2_WIDTHS_PT = [148, 80, 57, 80, 184.5, 40, 51, 97.5]      # 합 738 pt = 가로 구역 본문 폭 + 셀 안쪽 여백
T2_MARGINS = {"top": "851", "right": "1440", "bottom": "1440", "left": "851"}


def text(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def set_size(rpr, val):
    for tag in ("w:sz", "w:szCs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rpr.append(el)
        el.set(qn("w:val"), str(val))


def user_docx():
    for p in (os.path.join(MS, USER_NAME), os.path.join(MS, "old", USER_NAME)):
        if os.path.exists(p):
            return p
    raise SystemExit(f"⚠️ 사용자 편집본을 찾지 못했다: {USER_NAME}")


tpl = Document(SRC)
body = tpl.element.body

# 1) 서론 앞 쪽 나눔
usr = Document(user_docx()).element.body
u_h1 = next(p for p in usr.iter(qn("w:p")) if text(p).strip() == "1. Introduction")
u_pb = u_h1.getprevious()
assert any(b.get(qn("w:type")) == "page" for b in u_pb.iter(qn("w:br"))), "사용자 편집본의 서론 앞 문단이 쪽 나눔이 아니다"
t_h1 = next(p for p in body.iter(qn("w:p")) if text(p).strip() == "1. Introduction")
if not any(b.get(qn("w:type")) == "page" for b in t_h1.getprevious().iter(qn("w:br"))):
    pb = deepcopy(u_pb)
    for el in list(pb.iter(qn("w:lastRenderedPageBreak"))) + list(pb.iter(qn("w:proofErr"))):
        el.getparent().remove(el)
    t_h1.addprevious(pb)
    print("[1] 서론 앞 쪽 나눔 문단 추가")

# 2)·3) Table 2
tbl = next(t for t in body.iter(qn("w:tbl")) if text(t.find(qn("w:tr"))).startswith("StudyCountry"))
tblPr = tbl.find(qn("w:tblPr"))
tw = tblPr.find(qn("w:tblW"))
tw.set(qn("w:w"), "5000"); tw.set(qn("w:type"), "pct")
if tblPr.find(qn("w:tblLayout")) is None:
    lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed")
    anchor = tblPr.find(qn("w:tblCellMar"))
    if anchor is None:
        anchor = tblPr.find(qn("w:tblLook"))
    anchor.addprevious(lay)
twips = [round(w * 20) for w in T2_WIDTHS_PT]
for gc, w in zip(tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol")), twips):
    gc.set(qn("w:w"), str(w))
pct = [round(w / sum(T2_WIDTHS_PT) * 5000) for w in T2_WIDTHS_PT]
pct[4] += 5000 - sum(pct)
for tr in tbl.findall(qn("w:tr")):
    tcs = tr.findall(qn("w:tc"))
    if len(tcs) == len(pct):
        for tc, v in zip(tcs, pct):
            e = tc.find(qn("w:tcPr") + "/" + qn("w:tcW"))
            e.set(qn("w:w"), str(v)); e.set(qn("w:type"), "pct")
for rpr in tbl.iter(qn("w:rPr")):
    set_size(rpr, T2_FONT)
for jc in tbl.iter(qn("w:jc")):                       # 셀 문단 양쪽 정렬 → 왼쪽(다른 표와 같게; 여러 줄 셀의 낱말 간격이 벌어진다)
    if jc.getparent().tag == qn("w:pPr") and jc.get(qn("w:val")) == "both":
        jc.set(qn("w:val"), "left")
note = tbl.getnext()
assert text(note).strip().startswith("Note."), "Table 2 뒤 문단이 주석이 아니다"
for r in note.iter(qn("w:r")):
    rpr = r.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr"); r.insert(0, rpr)
    set_size(rpr, T2_FONT)
sect = note.getnext()
mar = sect.find(".//" + qn("w:pgMar"))
assert mar is not None, "Table 2 주석 뒤 문단이 구역 나눔이 아니다"
for k, v in T2_MARGINS.items():
    mar.set(qn("w:" + k), v)
sp = sect.find(qn("w:pPr") + "/" + qn("w:spacing"))
sp.set(qn("w:before"), "0"); sp.set(qn("w:after"), "0")
print(f"[2] Table 2: 폭 100 %·고정 열 폭 {twips} · 글꼴 {T2_FONT / 2:g} pt(표·주석) · 구역 여백 {T2_MARGINS}")

tpl.save(DST)
print("[저장]", os.path.relpath(DST, BASE))
