# -*- coding: utf-8 -*-
"""
Paper32 — 사용자 작도 그림(01_논문작업/Figure.pptx) 2건 수정 (2026-09-19, 최종 검토 D11·D8)

① Fig. 1 PRISMA — 기타 방법 열: 보조 검색의 "확보 전 배제 2건(학술지 논문 아님)"을 'Reports not retrieved' 에서
   'Records excluded' 로 옮긴다. 미확보가 아니라 적격성(문헌 유형)으로 걸러낸 것이므로 PRISMA 2020 상 선별 단계 배제가 맞다.
   → Records excluded 663 → 665 · Reports sought 94 → 92 · Reports not retrieved 7 → 5 (평가 87 불변)
   결과: 그림의 미확보 6 + 5 = 11 = 본문(4.6) "11건".
② Fig. 6 개념 틀 — 역방향 연구의 다수(조합 88건 중 64건)는 결과가 음향 측정이 아니라 사운드스케이프 평가였다(3.7절).
   ACTIVITY & OCCUPANCY → SOUNDSCAPE APPRAISAL 점선 빨간 화살표 + 라벨 "Reverse (appraisal)" 추가.
수치는 make_fig1_prisma_v2.py 의 합산 규칙(같이 고친다)에서 읽는다 — 하드코딩 없음.
백업: 01_논문작업/old/Figure_before_fig1_fig6_20260919.pptx
"""
import os, sys, copy, shutil, importlib.util
from pptx import Presentation
from pptx.oxml.ns import qn

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
PPTX = os.path.join(BASE, "..", "01_논문작업", "Figure.pptx")
BAK = os.path.join(BASE, "..", "01_논문작업", "old", "Figure_before_fig1_fig6_20260919.pptx")

spec = importlib.util.spec_from_file_location("f1", os.path.join(BASE, "make_fig1_prisma_v2.py"))
f1 = importlib.util.module_from_spec(spec); spec.loader.exec_module(f1)
O = f1.O
NEW = {"Records excluded": O["excluded"], "Reports sought for retrieval": O["sought"], "Reports not retrieved": O["not_retrieved"]}
print("[정본] 기타 방법 열:", NEW, "| assessed", O["assessed"])

if not os.path.exists(BAK):
    shutil.copy2(PPTX, BAK); print("[백업]", os.path.basename(BAK))
prs = Presentation(PPTX)


def leaves(shapes):
    for s in shapes:
        if s.shape_type == 6:
            yield from leaves(s.shapes)
        else:
            yield s


# ── ① Fig. 1 ──
s1 = next(sl for sl in prs.slides if any(s.has_text_frame and "Identification of studies via other methods" in s.text_frame.text for s in leaves(sl.shapes)))
other_left = min(s.left for s in leaves(s1.shapes) if s.has_text_frame and "Identification of studies via other methods" in s.text_frame.text)
changed = 0
for s in leaves(s1.shapes):
    if not s.has_text_frame or s.left < other_left:          # 오른쪽(기타 방법) 열만
        continue
    paras = s.text_frame.paragraphs
    head = paras[0].text.strip()
    if head in NEW and len(paras) >= 2:
        run = paras[-1].runs[0]
        new = f"n = {NEW[head]:,}"
        if run.text != new:
            print(f"   {head}: {run.text} → {new}"); run.text = new; changed += 1
print(f"[Fig. 1] 글상자 {changed}개 수정")

# ── ② Fig. 6 ──
s2 = next(sl for sl in prs.slides if any(s.has_text_frame and "SOUNDSCAPE APPRAISAL" in s.text_frame.text for s in leaves(sl.shapes)))
L = list(leaves(s2.shapes))
act = next(s for s in L if s.has_text_frame and s.text_frame.text.startswith("ACTIVITY & OCCUPANCY"))
app = next(s for s in L if s.has_text_frame and s.text_frame.text.startswith("SOUNDSCAPE APPRAISAL"))
direct = next(s for s in L if s.has_text_frame and s.text_frame.text.strip() == "Direct")
red = next(s for s in L if s.shape_type == 9 and s._element.spPr.find(".//" + qn("a:srgbClr")) is not None
           and s._element.spPr.find(".//" + qn("a:srgbClr")).get("val") == "C00000"
           and s._element.spPr.find(qn("a:prstGeom")).get("prst") == "straightConnector1")
if any(s.name == "Reverse appraisal arrow" for s in L):
    print("[Fig. 6] 이미 추가돼 있음 — 건너뜀")
else:
    y = (max(act.top, app.top) + min(act.top + act.height, app.top + app.height)) // 2     # 두 상자가 겹치는 높이의 가운데
    x1, x2 = act.left + act.width, app.left
    ids = [int(e.get("id")) for e in s2._element.iter(qn("p:cNvPr"))]
    arrow = copy.deepcopy(red._element)
    nv = arrow.find(".//" + qn("p:cNvPr")); nv.set("id", str(max(ids) + 1)); nv.set("name", "Reverse appraisal arrow")
    xfrm = arrow.spPr.find(qn("a:xfrm"))
    for a in ("flipV", "flipH", "rot"):
        if a in xfrm.attrib:
            del xfrm.attrib[a]
    xfrm.find(qn("a:off")).set("x", str(x1)); xfrm.find(qn("a:off")).set("y", str(y))
    xfrm.find(qn("a:ext")).set("cx", str(x2 - x1)); xfrm.find(qn("a:ext")).set("cy", "0")
    ln = arrow.spPr.find(qn("a:ln"))
    dash = ln.makeelement(qn("a:prstDash"), {"val": "sysDash"})
    ln.find(qn("a:solidFill")).addnext(dash)                      # solidFill → prstDash → tailEnd 순서
    for st in arrow.findall(".//" + qn("p:stCxn")) + arrow.findall(".//" + qn("p:endCxn")):
        st.getparent().remove(st)                                  # 복제 원본의 연결점 정보 제거
    red._element.addnext(arrow)

    label = copy.deepcopy(direct._element)
    nv = label.find(".//" + qn("p:cNvPr")); nv.set("id", str(max(ids) + 2)); nv.set("name", "Reverse appraisal label")
    lx = label.spPr.find(qn("a:xfrm"))
    w = 2450000
    lx.find(qn("a:off")).set("x", str(x1 + 60000)); lx.find(qn("a:off")).set("y", str(y + 70000))
    lx.find(qn("a:ext")).set("cx", str(w))
    r = label.find(".//" + qn("a:r"))
    r.find(qn("a:t")).text = "Reverse (appraisal)"
    fill = r.find(qn("a:rPr")).find(qn("a:solidFill"))
    for ch in list(fill):
        fill.remove(ch)
    fill.append(fill.makeelement(qn("a:srgbClr"), {"val": "C00000"}))
    direct._element.addnext(label)
    print(f"[Fig. 6] 점선 화살표 추가: x {x1}→{x2}, y {y} · 라벨 'Reverse (appraisal)'")

prs.save(PPTX)
print("[저장]", os.path.abspath(PPTX))
