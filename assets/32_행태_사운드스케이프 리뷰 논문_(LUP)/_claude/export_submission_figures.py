# -*- coding: utf-8 -*-
"""
Paper32 — 투고용 그림 Fig 2–5 저장 (2026-09-20)
matplotlib 그림의 벡터 PDF(_claude/figures/*.pdf)를 600 dpi PNG 로 뽑아 투고 폴더의 Figure/ 에 'Fig N.png' 로 둔다.
Fig 1·Fig 6 은 사용자가 Figure.pptx 에서 직접 저장한다(이 스크립트는 건드리지 않는다).
사용: python export_submission_figures.py [투고 폴더 이름]   (기본 260921_LUP_투고)
"""
import os, sys
import fitz
from PIL import Image

sys.stdout.reconfigure(encoding="utf-8")
Image.MAX_IMAGE_PIXELS = None
BASE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE, "figures")
DST = os.path.join(BASE, "..", "01_논문작업", sys.argv[1] if len(sys.argv) > 1 else "260921_LUP_투고", "Figure")
MAP = {"Fig 2": "Fig7_GeoTime", "Fig 3": "Fig8_Quality", "Fig 4": "Fig2_Forest", "Fig 5": "Fig4_DirectionMap"}   # 원고의 <<FIG:…>> 순서
DPI = 600

for out, name in MAP.items():
    pdf, png = os.path.join(SRC, name + ".pdf"), os.path.join(SRC, name + ".png")
    assert abs(os.path.getmtime(pdf) - os.path.getmtime(png)) < 120, f"{name}: PDF 와 PNG 의 생성 시각이 다르다 — 그림 스크립트를 다시 돌릴 것"
    page = fitz.open(pdf)[0]
    path = os.path.join(DST, out + ".png")
    page.get_pixmap(dpi=DPI, alpha=False).save(path)
    im = Image.open(path)
    im.save(path, dpi=(DPI, DPI), optimize=True)
    print(f"{out}.png ← {name}.pdf · {im.size[0]}×{im.size[1]} px · {DPI} dpi · 폭 {page.rect.width / 72 * 25.4:.0f} mm")
