# -*- coding: utf-8 -*-
"""
Paper32 — 보충자료의 포함 연구 서지 [S1]–[S113] 을 APA 7 로 (1단계: 서지 생성·검토용 출력)

본문 참고문헌과 겹치는 60건은 apa/refs_apa.json 의 문자열을 그대로 쓴다(연도 접미사 a/b 는 뗀다).
나머지는 Crossref 레코드로 짜고, 저자·연도·권은 번호식 서지와 교차 확인한다(build_apa_refs.py 의 함수 재사용).
출력: apa/supp_refs_apa.json [{s, vanc, apa, source}] — 제목 대소문자는 supp_title_case.json(수동 확인분)으로 덮어쓴다.
"""
import os, re, sys, json, glob, time
from docx import Document

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.argv = sys.argv[:1]
import build_apa_refs as B

WORK = os.path.join(HERE, "..", "..", "01_논문작업")
sup = sorted(glob.glob(os.path.join(WORK, "supplementary", "Supplementary_material_*.docx")))[-1]
_num = os.path.join(WORK, "old", "Supplementary_material_numbered_20260920.docx")     # APA 로 바꾸기 전 판에서 번호식 서지를 읽는다
if os.path.exists(_num):
    sup = _num
main = json.load(open(os.path.join(HERE, "refs_apa.json"), encoding="utf-8"))
by_doi = {r["doi"]: r for r in main if r["doi"]}
by_title = {B.re.sub(r"\W+", "", r["vanc"].split(". ")[1].lower())[:50]: r for r in main}
cache = json.load(open(B.CACHE, encoding="utf-8"))
tc_path = os.path.join(HERE, "supp_title_case.json")
TITLE_FIX = json.load(open(tc_path, encoding="utf-8")) if os.path.exists(tc_path) else {}

# Crossref 레코드가 불완전한 포함 연구 — 번호식 서지를 만들 때 원문 1쪽·머리글로 확인해 둔 값(insert_citations.py 의 STRING_FIX 와 같은 근거)
OVERRIDE = {
    7: "Ba, M., Li, Z., & Kang, J. (2024). Research on the combined effects of plant odor and traffic noise on crowd behaviors in urban environments. "
       "*Landscape Architecture Frontiers*, *12*(6), 46–63. https://doi.org/10.15302/j-laf-1-020106",
    91: "Sun, Q., Cheng, Q., Tian, J., & Zhou, Y. (2026). A perceived acoustic landscape model for Zhangjiajie National Forest Park. "
        "*Journal of Engineering, Project, and Production Management*, *16*(3), Article 2025-228. https://doi.org/10.32738/jeppm-2025-228",
}
TEXT_FIX = [("ADEJUBE, S. A.", "Adejube, S. A."),
            ("*STUDIES IN ENGINEERING AND EXACT SCIENCES*", "*Studies in Engineering and Exact Sciences*"),
            ("*The European Physical Journal Special Topics*. https", "*The European Physical Journal Special Topics*. Advance online publication. https")]

out, warn = [], []
for p in Document(sup).paragraphs:
    m = re.match(r"^\[S(\d+)\] (.+)$", p.text.strip())
    if not m:
        continue
    s_no, vanc = int(m.group(1)), m.group(2).strip()
    d = re.search(r"doi:(\S+?)\.?$", vanc)
    doi = d.group(1).lower() if d else ""
    hit = by_doi.get(doi) or by_title.get(re.sub(r"\W+", "", vanc.split(". ")[1].lower())[:50])
    if hit:
        apa = re.sub(r"\((\d{4})[a-z]\)\.", r"(\1).", hit["apa"], count=1)
        out.append({"s": s_no, "vanc": vanc, "apa": apa, "source": "main"}); continue
    if not doi:
        out.append({"s": s_no, "vanc": vanc, "apa": "", "source": "manual"}); warn.append(f"[S{s_no}] DOI 없음: {vanc[:80]}"); continue
    if doi not in cache:
        rec = B.get(doi)
        if rec is None:
            out.append({"s": s_no, "vanc": vanc, "apa": "", "source": "manual"}); warn.append(f"[S{s_no}] Crossref 조회 실패: {doi}"); continue
        cache[doi] = {k: rec.get(k) for k in ("author", "title", "container-title", "volume", "issue", "page", "article-number",
                                              "published-print", "published-online", "issued", "DOI", "type", "publisher", "editor")}
        json.dump(cache, open(B.CACHE, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        time.sleep(0.25)
    rec = cache[doi]
    fam, yr, apa, people = B.apa_from(rec, vanc)
    v = B.parse_vanc(vanc)
    k = len(v["family"])
    if [f.lower() for f in fam[:k]] != [f.lower() for f in v["family"]]:
        warn.append(f"[S{s_no}] 저자 불일치 — 번호식 {v['family'][:4]} | Crossref {fam[:4]}")
    if yr != v["year"]:
        warn.append(f"[S{s_no}] 연도 불일치 — 번호식 {v['year']} | Crossref {yr}")
    if (rec.get("volume") or "") != v["vol"].split("(")[0] and s_no not in OVERRIDE:
        warn.append(f"[S{s_no}] 권 불일치 — 번호식 '{v['vol']}' | Crossref '{rec.get('volume')}'")
    if rec.get("type") != "journal-article":
        warn.append(f"[S{s_no}] 유형 {rec.get('type')}: {apa[:100]}")
    t = re.search(r"\)\. (.+?)([.?!]) \*", apa)
    if t and t.group(1) in TITLE_FIX:
        apa = apa.replace(t.group(1), TITLE_FIX[t.group(1)], 1)
    for x, y in TEXT_FIX:
        apa = apa.replace(x, y)
    if s_no in OVERRIDE:
        assert OVERRIDE[s_no].split(" (")[0] == apa.split(" (")[0] and doi in OVERRIDE[s_no], f"S{s_no}: 덮어쓸 서지가 이 문헌이 아니다"
        apa = OVERRIDE[s_no]
    out.append({"s": s_no, "vanc": vanc, "apa": apa, "source": "crossref"})
json.dump(out, open(os.path.join(HERE, "supp_refs_apa.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(f"[보충자료 서지] {len(out)}건 · 본문 목록에서 가져온 것 {sum(o['source'] == 'main' for o in out)} · Crossref {sum(o['source'] == 'crossref' for o in out)} · 직접 표기 필요 {sum(o['source'] == 'manual' for o in out)}")
for w in warn:
    print("  ⚠️", w)
for u in B.apa_from.used_vanc:
    print("  ↪ 번호식 서지의 저자 사용:", u)
