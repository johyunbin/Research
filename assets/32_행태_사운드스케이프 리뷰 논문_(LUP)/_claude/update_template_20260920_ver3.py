# -*- coding: utf-8 -*-
"""
Paper32 — 서식 템플릿 갱신 3차 (2026-09-20)

사용자가 빌드본 Manuscript_KO_20260920_ver6.docx 에서 그림·표 캡션 글꼴을 12 pt 로 키웠다("이걸로 반영해").
  · Fig. 1–6, Table 1·3·4 캡션: 런의 글꼴 크기 지정을 없애 문서 기본값(12 pt)을 따르게 함
  · Table 2 캡션은 11 pt 그대로(가로 한 쪽 맞춤) · 표 주석은 모두 11 pt 그대로
  · (추가) Table 3 행 최소 높이 291 → 278: 12 pt 캡션 때문에 주석이 다음 쪽으로 넘어가던 것을 한 쪽으로
  · 3.3 제목 앞 빈 줄은 서식이 아니라 원고 표지(<<NOGAP>>)로 다룬다 — Manuscript_KO.md 에서 그 표지를 지웠다
템플릿의 같은 라벨 캡션을 사용자 값으로 맞춘다. 사용자 문서에 없는 라벨(옛 그림·표 견본)은 다수 규칙(12 pt)을 따른다.

  templates/Manuscript_KO_format_20260920_ver2.docx → templates/Manuscript_KO_format_20260920_ver3.docx
"""
import os, re, sys
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE, "templates", "Manuscript_KO_format_20260920_ver2.docx")
DST = os.path.join(BASE, "templates", "Manuscript_KO_format_20260920_ver3.docx")
MS = os.path.join(BASE, "..", "01_논문작업")
USER_NAME = "Manuscript_KO_20260920_ver6.docx"            # 사용자가 캡션 크기를 고친 빌드본(재빌드 뒤에는 old/ 에 있다)
LABEL = re.compile(r"^((?:Table|Fig\.) [A-Z]?\d+)\.")


def text(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def user_docx():
    for p in (os.path.join(MS, USER_NAME), os.path.join(MS, "old", USER_NAME)):
        if os.path.exists(p):
            return p
    raise SystemExit(f"⚠️ 사용자 편집본을 찾지 못했다: {USER_NAME}")


def run_size(p):
    """캡션 문단의 글꼴 크기(반포인트) — 글자가 있는 런에 지정이 없으면 None(문서 기본값)."""
    vals = set()
    for r in p.findall(qn("w:r")):
        if r.find(qn("w:t")) is None:
            continue
        sz = r.find(qn("w:rPr") + "/" + qn("w:sz"))
        vals.add(sz.get(qn("w:val")) if sz is not None else None)
    assert len(vals) == 1, f"캡션 런의 글꼴 크기가 섞여 있다: {text(p)[:40]} {vals}"
    return vals.pop()


def set_size(p, val):
    rprs = [r.find(qn("w:rPr")) for r in p.findall(qn("w:r"))] + [p.find(qn("w:pPr") + "/" + qn("w:rPr"))]
    for rpr in rprs:
        if rpr is None:
            continue
        for tag in ("w:sz", "w:szCs"):
            el = rpr.find(qn(tag))
            if val is None:
                if el is not None:
                    rpr.remove(el)
            else:
                if el is None:
                    el = OxmlElement(tag)
                    rpr.append(el)
                el.set(qn("w:val"), val)


src = user_docx()
print("[입력]", os.path.relpath(src, BASE))
user = {}
for p in Document(src).element.body.iter(qn("w:p")):
    m = LABEL.match(text(p).strip())
    if m and p.getparent().tag == qn("w:body"):
        user[m.group(1)] = run_size(p)
sizes = [v for v in user.values()]
majority = max(set(sizes), key=sizes.count)
print("[사용자 캡션 크기]", {k: (int(v) / 2 if v else "기본 12") for k, v in user.items()})
assert majority is None, "사용자 편집본의 캡션 다수가 12 pt(지정 없음)가 아니다 — 입력 파일 확인"

tpl = Document(SRC)
n = 0
for p in tpl.element.body.iter(qn("w:p")):
    m = LABEL.match(text(p).strip())
    if m and p.getparent().tag == qn("w:body"):
        lab = m.group(1)
        set_size(p, user.get(lab, majority))
        n += 1
        print(f"  {lab:9s} → {int(user[lab]) / 2 if user.get(lab) else 12:g} pt" + ("" if lab in user else "  (사용자 문서에 없는 견본 — 다수 규칙)"))
# Table 3 행 최소 높이 291 → 278(Table 1 과 같은 값). 캡션이 12 pt 가 되면서 Table 3 주석의 끝 두 줄이 다음 쪽으로
# 넘어갔다(사용자 ver6 에서도 같음). 행마다 0.65 pt 줄이면 캡션·표·주석이 22쪽 한 쪽에 들어간다(Word 실측, 아래 여유 약 16 pt).
T3_ROW_H = "278"
t3 = next(t for t in tpl.element.body.iter(qn("w:tbl")) if text(t.find(qn("w:tr"))).startswith("Analysisk"))
for h in t3.iter(qn("w:trHeight")):
    h.set(qn("w:val"), T3_ROW_H)
print(f"[Table 3] 행 최소 높이 → {T3_ROW_H} twip")

tpl.save(DST)
print(f"[저장] {os.path.relpath(DST, BASE)} · 캡션 {n}개")
