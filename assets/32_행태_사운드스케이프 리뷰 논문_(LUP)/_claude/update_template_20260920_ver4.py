# -*- coding: utf-8 -*-
"""
Paper32 — 서식 템플릿 갱신 4차 (2026-09-20)
사용자가 빌드본 Manuscript_KO_20260920_ver13.docx 에서 초록 본문 문단의 줄 간격 지정(w:spacing line=420)을 없앴다
(본문과 같은 기본 줄 간격을 따르게 함). 템플릿의 ABSTRACT 다음 문단(초록 본문 견본)에서 같은 지정을 뺀다.
  templates/Manuscript_KO_format_20260920_ver3.docx → templates/Manuscript_KO_format_20260920_ver4.docx
"""
import os, sys
from docx import Document
from docx.oxml.ns import qn

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE, "templates", "Manuscript_KO_format_20260920_ver3.docx")
DST = os.path.join(BASE, "templates", "Manuscript_KO_format_20260920_ver4.docx")
d = Document(SRC)
P = d.paragraphs
i = next(k for k, p in enumerate(P) if p.text.strip() == "ABSTRACT")
ppr = P[i + 1]._p.pPr
sp = ppr.find(qn("w:spacing"))
assert sp is not None and sp.get(qn("w:line")) == "420", "초록 본문 견본의 줄 간격 지정이 예상과 다르다"
ppr.remove(sp)
d.save(DST)
print("[저장]", os.path.relpath(DST, BASE), "— 초록 본문 문단의 줄 간격 지정 제거")
