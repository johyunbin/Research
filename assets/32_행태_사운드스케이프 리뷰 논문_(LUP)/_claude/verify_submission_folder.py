# -*- coding: utf-8 -*-
"""
Paper32 — 투고 폴더 기계 대조 (읽기 전용)

제출 파일들이 서로, 그리고 영문 정본(Manuscript_EN.md)과 같은 말을 하는지 본다. 파일은 고치지 않는다.
  ① 03 초록·키워드 = 정본  ② 02 표지의 제목·선언문 = 정본  ③ 04 익명 원고의 문단 = 정본 본문(OSF 주소만 가림) · 표 4 · 그림 6 · 서지 수
  ④ 하이라이트·커버레터·초록에 나온 수치가 본문에 같은 값으로 있는가  ⑤ 05 보충자료: 제목, Table S2 113행 ↔ 서지 [S1]–[S113]
  ⑥ 익명성: 01·03·04·05 의 본문과 문서 속성  ⑦ 그림 파일 Fig 1–6: 존재·해상도, 04 에 들어간 그림과 같은 그림인가(축소 비교)
사용: python verify_submission_folder.py [투고 폴더 이름]      문제가 있으면 exit 1
"""
import os, re, sys, io, zipfile
from docx import Document
from docx.oxml.ns import qn
from PIL import Image, ImageChops

sys.stdout.reconfigure(encoding="utf-8")
Image.MAX_IMAGE_PIXELS = None
BASE = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.join(BASE, "..", "01_논문작업")
SUB = os.path.join(WORK, sys.argv[1] if len(sys.argv) > 1 else "260921_LUP_투고")
F = {k: os.path.join(SUB, v) for k, v in {"cover": "00_Cover_Letter.docx", "hl": "01_Highlights.docx", "title": "02_Title Page.docx",
                                           "abs": "03_Abstract.docx", "ms": "04_Manuscript_without author details.docx",
                                           "supp": "05_Supplementary_material.docx"}.items()}
NUM = re.compile(r"(?<![A-Za-z])[+\-−]?\d[\d,]*(?:\.\d+)?%?")
IDENT = re.compile(r"Hyun In|Jo, H\. I\.?,? \(|Hanyang|best2012|osf\.io|조현", re.I)
problems, notes = [], []


def plain(s):
    s = re.sub(r"\*\*(.+?)\*\*", r"\1", s)
    s = re.sub(r"(?<![\\*])\*([^*\n]+?)\*", r"\1", s)
    return re.sub(r"\s+", " ", s.replace("\\*", "*")).strip()


def paras(path):
    return [re.sub(r"\s+", " ", p.text).strip() for p in Document(path).paragraphs if p.text.strip()]


md = open(os.path.join(WORK, "Manuscript_EN.md"), encoding="utf-8").read().split("\n")
title = plain(next(l[2:] for l in md if l.startswith("# ")))


def block(head, stop_prefix="## "):
    i = md.index(head)
    out = []
    for l in md[i + 1:]:
        if l.startswith(stop_prefix):
            break
        out.append(l)
    return out


# ① 초록
ab = [plain(l) for l in block("## Abstract") if l.strip() and not l.startswith(("---", "<<"))]
got = paras(F["abs"])
if got[1:3] != ab[:2]:
    problems.append("03 초록·키워드가 영문 정본과 다르다")
n_abs = len(ab[0].split())
notes.append(f"초록 {n_abs}단어 · 키워드 {len(ab[1].split(':', 1)[1].split(';'))}개")
if n_abs > 250:
    problems.append(f"초록이 250단어를 넘는다({n_abs})")

# ② 표지
tp = paras(F["title"])
if tp[0] != title:
    problems.append(f"02 표지의 제목이 정본과 다르다: {tp[0][:60]}")
decl = [plain(l) for l in block("## Declarations") if l.strip() and not l.startswith(("---", "<<"))]
for k in range(0, len(decl) - 1, 2):
    head, body = decl[k], decl[k + 1]
    if head not in tp:
        problems.append(f"02 표지에 '{head}' 절이 없다")
    elif tp[tp.index(head) + 1] != body:
        problems.append(f"02 표지의 '{head}' 문장이 정본과 다르다")

# ③ 익명 원고
i0 = next(k for k, l in enumerate(md) if l.startswith("## 1. Introduction"))
i1 = md.index("## Declarations")
i2 = md.index("## References")
want = []
for l in md[i0:i1] + md[i2:]:
    s = l.strip()
    if not s or s.startswith(("|", "<<", "---", "<!--", ">")):
        continue
    s = plain(re.sub(r"^#{2,3}\s+", "", s))
    want.append(re.sub(r"osf\.io/[A-Za-z0-9]+", "registration link blinded for review", s))
ms_doc = Document(F["ms"])
have = [re.sub(r"\s+", " ", p.text).strip() for p in ms_doc.paragraphs if p.text.strip()]
caps = [h for h in have if re.match(r"^Fig\. \d\.", h)]
have_cmp = [h for h in have if not re.match(r"^Fig\. \d\.", h)]
if have_cmp != want:
    import difflib
    d = [x for x in difflib.unified_diff(want, have_cmp, lineterm="", n=0) if x[:1] in "+-" and x[:3] not in ("+++", "---")]
    problems.append(f"04 익명 원고의 문단이 정본과 다르다({len(d)}줄): " + " ‖ ".join(x[:90] for x in d[:4]))
n_tbl = len(ms_doc.tables)
n_fig = len(ms_doc.element.body.findall(".//" + qn("w:drawing")))
k = have.index("References")
n_ref = len(have) - k - 1
notes.append(f"04: 문단 {len(have)} · 표 {n_tbl} · 그림 {n_fig}(캡션 {len(caps)}) · 서지 {n_ref}")
if (n_tbl, n_fig, len(caps)) != (4, 6, 6):
    problems.append(f"04 의 표·그림 수가 4·6·6 이 아니다: {n_tbl}·{n_fig}·{len(caps)}")

# ④ 수치
body_text = " ".join(have[:k]) + " " + " ".join(" ".join(c.text for c in r.cells) for t in ms_doc.tables for r in t.rows)
body_nums = {x.replace("−", "-").replace(",", "") for x in NUM.findall(body_text)}
for name, key in (("하이라이트", "hl"), ("커버레터", "cover"), ("초록", "abs")):
    txt = " ".join(paras(F[key]))
    if key == "cover":
        txt = txt.split("Sincerely")[0]
        txt = re.sub(r"\b(?:January|February|March|April|May|June|July|August|September|October|November|December) \d{1,2}, \d{4}", "", txt)
    miss = sorted({x for x in (y.replace("−", "-").replace(",", "") for y in NUM.findall(txt)) if x not in body_nums and x.lstrip("+-") not in {"2016", "2023", "2025"}})
    if miss:
        problems.append(f"{name}의 수치가 본문에 없다: {miss}")
    else:
        notes.append(f"{name}의 수치는 모두 본문에 있다")
hl = paras(F["hl"])[1:]
over = [(len(h.lstrip('• ').strip()), h) for h in hl if len(h.lstrip("• ").strip()) > 85]
if not 3 <= len(hl) <= 5 or over:
    problems.append(f"하이라이트 개수·길이 위반: {len(hl)}개 · {over}")
notes.append("하이라이트 글자 수 " + str([len(h.lstrip('• ').strip()) for h in hl]))

# ⑤ 보충자료
sp = Document(F["supp"])
sps = [re.sub(r"\s+", " ", p.text).strip() for p in sp.paragraphs if p.text.strip()]
if title not in sps[:3]:
    problems.append("05 보충자료 머리의 제목이 정본과 다르다: " + " / ".join(x[:70] for x in sps[:3]))
refs = {int(m.group(1)): p for p in sps for m in [re.match(r"^\[S(\d+)\] ", p)] if m}
rows = [(r.cells[0].text.strip(), r.cells[1].text.strip()) for r in sp.tables[1].rows[1:]]
bad = []
for lab, ref in rows:
    e = refs.get(int(ref.strip("[]S")), "")
    fam = re.split(r" et al\.| &| \(", lab)[0].strip()
    yr = re.search(r"\((\d{4})", lab).group(1)
    if not e.split("] ", 1)[-1].startswith(fam) or f"({yr}" not in e:
        bad.append(lab)
if len(rows) != 113 or sorted(refs) != list(range(1, 114)) or bad:
    problems.append(f"05: Table S2 {len(rows)}행 · 서지 {len(refs)}건 · 행↔서지 불일치 {bad[:5]}")
else:
    notes.append("05: Table S2 113행 ↔ 서지 [S1]–[S113] 대응 일치")

# ⑥ 익명성
for key in ("hl", "abs", "ms", "supp"):
    d = Document(F[key])
    texts = [p.text for p in d.paragraphs] + [c.text for t in d.tables for r in t.rows for c in r.cells]
    hits = sorted({m.group() for t in texts for m in IDENT.finditer(t)})
    if key == "supp":
        hits = [h for h in hits if not h.lower().startswith("jo, h")]      # 포함 연구의 서지로 실린 저자명은 식별 정보가 아니다
    cp = d.core_properties
    if hits or cp.author or cp.last_modified_by:
        problems.append(f"{os.path.basename(F[key])}: 저자를 드러내는 정보 — 본문 {hits} · 속성 '{cp.author}'/'{cp.last_modified_by}'")
notes.append("익명성: 01·03·04·05 본문과 문서 속성 확인")

# ⑦ 그림
z = zipfile.ZipFile(F["ms"])
rels = {m.group(1): m.group(2) for m in re.finditer(r'<Relationship Id="([^"]+)"[^>]*Target="(media/[^"]+)"', z.read("word/_rels/document.xml.rels").decode("utf8"))}
order = re.findall(r'r:embed="([^"]+)"', z.read("word/document.xml").decode("utf8"))
for n, rid in enumerate(order, 1):
    fp = os.path.join(SUB, "Figure", f"Fig {n}.png")
    if not os.path.exists(fp):
        problems.append(f"Figure/Fig {n}.png 없음"); continue
    a = Image.open(fp).convert("L")
    b = Image.open(io.BytesIO(z.read("word/" + rels[rid]))).convert("L")
    dpi = Image.open(fp).info.get("dpi", (0, 0))[0]
    ra, rb = a.size[0] / a.size[1], b.size[0] / b.size[1]
    diff = ImageChops.difference(a.resize((300, 240)), b.resize((300, 240)))
    px = list(diff.getdata())
    big = sum(1 for v in px if v > 60) / len(px)
    same = abs(ra - rb) < 0.02 and big < 0.03          # PDF 와 PNG 의 여백 차이(가로세로비 1 % 안팎)는 같은 그림으로 본다
    notes.append(f"Fig {n}: {a.size[0]}×{a.size[1]} px · {dpi:.0f} dpi · 원고 속 그림과 {'같음' if same else '다름'}(차이 화소 {big:.1%})")
    if not same:
        problems.append(f"Fig {n}: 폴더의 그림 파일과 원고에 들어간 그림이 다르다(가로세로비 {ra:.3f}/{rb:.3f} · 차이 화소 {big:.1%})")

for x in notes:
    print("  ·", x)
print(f"[투고 폴더 대조] 문제 {len(problems)}건")
for x in problems:
    print("  ⚠️", x)
sys.exit(1 if problems else 0)
