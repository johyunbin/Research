# -*- coding: utf-8 -*-
"""
Paper32 — 참고문헌 APA 7 변환 1단계: 번호식 서지 92건 → APA 7 서지 + 본문 인용에 쓸 저자·연도

입력  : 번호식 정본(인자로 준 md; 기본 01_논문작업/old/Manuscript_KO_numbered_20260920.md)의 References
방법  : DOI 가 있는 서지는 Crossref 레코드(전체 저자·권·호·쪽/논문번호)를 받아 APA 7 로 짠다(캐시 apa/crossref_cache.json).
        저자·연도·권·쪽은 이미 검증을 거친 번호식 서지와 교차 확인한다 — 어긋나면 번호식 서지를 따른다(MANUAL·FIX).
        DOI 가 없는 단행본·표준·학술지 1건은 직접 적는다.
출력  : apa/refs_apa.json  [{num, doi, authors:[family…], n_auth, year, apa, included}]
"""
import os, re, sys, json, time, urllib.request, urllib.error

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
WORK = os.path.join(BASE, "..", "01_논문작업")
SRC = sys.argv[1] if len(sys.argv) > 1 else os.path.join(WORK, "old", "Manuscript_KO_numbered_20260920.md")
CACHE = os.path.join(HERE, "crossref_cache.json")
UA = {"User-Agent": "paper32-SR/0.2 (mailto:wh8502@naver.com)"}

# DOI 가 없는 서지 — 번호식 서지의 내용을 APA 7 로 옮겨 적는다(키 = 번호식 서지의 앞부분)
MANUAL = {
    "Whyte WH. The Social Life of Small Urban Spaces":
        (["Whyte"], "1980", "Whyte, W. H. (1980). *The social life of small urban spaces*. Conservation Foundation."),
    "Gehl J. Life Between Buildings":
        (["Gehl"], "2011", "Gehl, J. (2011). *Life between buildings: Using public space*. Island Press."),
    "Schafer RM. The Soundscape":
        (["Schafer"], "1994", "Schafer, R. M. (1994). *The soundscape: Our sonic environment and the tuning of the world*. Destiny Books."),
    "International Organization for Standardization. ISO 12913-1:2014":
        (["International Organization for Standardization"], "2014",
         "International Organization for Standardization. (2014). *Acoustics — Soundscape — Part 1: Definition and conceptual framework* (ISO Standard No. 12913-1:2014)."),
}
MANUAL.update({
    "Beeco JA, Hallo JC, Baldwin ED, McGuire FA.":
        (["Beeco", "Hallo", "Baldwin", "McGuire"], "2011",
         "Beeco, J. A., Hallo, J. C., Baldwin, E. D., & McGuire, F. A. (2011). An examination of the guided night hiking experience in parks and protected areas. *Journal of Park and Recreation Administration*, *29*(4), 72–88."),
    # DOI 가 Crossref 에 등록돼 있지 않다(원문 1쪽 서지로 확인해 둔 것)
    "Alishahi R, Sadeghi AR, Sholeh M.":
        (["Alishahi", "Sadeghi", "Sholeh"], "2021",
         "Alishahi, R., Sadeghi, A. R., & Sholeh, M. (2021). Soundscape assessment in historical urban spaces using sound walk method and Kano model. *International Journal of Human Capital in Urban Management*, *6*(1), 11–28. https://doi.org/10.22034/ijhcum.2021.01.02"),
})
# Crossref 레코드의 알려진 오류(번호식 서지를 만들 때 원문 1쪽으로 확인해 둔 것) — DOI → 고칠 필드
FIX = {
    "10.3389/fpsyg.2014.01361": {"page": "1361"},
    "10.1136/bmj.l6890": {"volume": "368"},            # BMJ 2020;368:l6890 (Crossref 레코드에 권 없음)
    "10.1136/bmj.n71": {"volume": "372"},              # BMJ 2021;372:n71
    # Crossref 가 스페인어 복합 성을 잘못 나눴다(given "Juan Miguel Barrigón" · family "Morillas") — 같은 저자가 다른 서지에서는
    # "Barrigón Morillas, J. M." 로 실려 있다(Montes González et al., 2023; Rey Gozalo et al., 2018). 외부 모델 검수(Gemini)에서 지적.
    "10.3390/app142311212": {"first_author": ["Barrigón Morillas", "J. M."]},      # Frontiers 논문번호가 Crossref 레코드에 없다(DOI 끝자리 = 논문번호)
}


# Table 2 에 연구 표기(저자·연도)로만 나오고 본문에 인용 번호가 없던 메타분석 기여 연구 — 저자–연도 방식에서는 표의 표기가 곧 인용이라
# 참고문헌에 있어야 한다(번호식 판에서는 보충자료 목록에만 있었다). 번호식 서지는 보충자료(번호식 보관본)에서 읽어 교차 확인한다.
EXTRA_DOIS = ["10.3390/f15101751", "10.1016/j.apacoust.2025.111101", "10.3390/acoustics7040064", "10.3390/f14122329", "10.1016/j.scs.2021.102860"]


def get(doi):
    url = "https://api.crossref.org/works/" + urllib.request.quote(doi, safe="/()") + "?mailto=wh8502@naver.com"
    for i in range(4):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=45) as r:
                return json.loads(r.read().decode("utf-8"))["message"]
        except urllib.error.HTTPError as e:
            if e.code == 404:
                return None
            time.sleep(3 * (i + 1))
        except Exception:
            time.sleep(3 * (i + 1))
    return None


MOJI = re.compile(r"[ÃÄÅÂÐ×Þ][^\x00-\x7f]")


def demoji(s):
    if not s or not MOJI.search(s):
        return s
    for enc in ("cp1252", "latin-1"):
        try:
            f = s.encode(enc).decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            continue
        if not MOJI.search(f) and "�" not in f:
            return f
    return s


def initials(given):
    """'Jian' → 'J.' · 'Joo Young' → 'J. Y.' · 'Jean-Luc' → 'J.-L.' · 'J. M.' → 'J. M.'"""
    out = []
    given = re.sub(r"\([^)]*\)", "", given)                    # "Yau‐Huo (Jimmy)" 의 별칭
    for part in re.split(r"\s+", given.strip()):
        if not part:
            continue
        hy = [h for h in re.split(r"[-‐‑‒–]", part) if h]
        out.append("-".join(h[0].upper() + "." for h in hy if h[0].isalpha()))
    return " ".join(x for x in out if x)


def year_of(m):
    for k in ("published-print", "published-online", "issued"):
        p = (m.get(k) or {}).get("date-parts") or []
        if p and p[0] and p[0][0]:
            return str(p[0][0])
    return ""


def parse_vanc(s):
    """번호식 서지에서 저자(성·머리글자)·연도·권·쪽을 읽는다 — 교차 확인용"""
    head = s.split(". ")[0]
    au = [a.strip() for a in head.split(",")]
    etal = any(a.startswith("et al") for a in au)
    au = [a for a in au if not a.startswith("et al")]
    fam = [re.sub(r"\s+[A-ZÀ-Ž]{1,4}$", "", a) for a in au]
    ini = [(re.search(r"\s([A-ZÀ-Ž]{1,4})$", a) or [None, ""])[1] for a in au]
    my = re.search(r"\. ((?:19|20)\d\d)(?:;([^:.]+))?(?::([^.]+))?\. doi:", s)
    return {"family": fam, "ini": ini, "etal": etal, "year": my.group(1) if my else "",
            "vol": (my.group(2) or "") if my else "", "page": (my.group(3) or "") if my else ""}


def apa_from(m, vanc):
    au = m.get("author") or []
    people = []
    for a in au:
        fam = demoji(a.get("family") or a.get("name") or "").strip()
        giv = demoji(a.get("given") or "").strip()
        people.append((fam, initials(giv)))
    fa = FIX.get((m.get("DOI") or "").lower(), {}).get("first_author")
    v = parse_vanc(vanc)
    k = len(v["family"])
    same = [f.lower() for f, _ in people[:k]] == [f.lower() for f in v["family"]] and (v["etal"] or len(people) == k)
    if not same and not v["etal"]:
        # Crossref 저자가 비었거나 틀린 레코드(원문 1쪽으로 확인해 번호식 서지에 바로잡아 둔 것) → 번호식 서지의 저자를 쓴다
        people = [(f, " ".join(c + "." for c in i)) for f, i in zip(v["family"], v["ini"])]
        apa_from.used_vanc.append(vanc[:60])
    if fa:
        people[0] = (fa[0], fa[1])
    names = [f"{f}, {i}".rstrip(", ") for f, i in people]
    if len(names) > 20:
        who = ", ".join(names[:19]) + ", . . . " + names[-1]
    elif len(names) > 1:
        who = ", ".join(names[:-1]) + ", & " + names[-1]
    else:
        who = names[0]
    yr = year_of(m)
    title = re.sub(r"\s+", " ", demoji((m.get("title") or [""])[0])).strip().rstrip(".")
    title = re.sub(r"</?[a-z]+>", "", title).replace("‐", "-").replace("‑", "-")
    title = re.sub(r": ([a-z])", lambda x: ": " + x.group(1).upper(), title)      # APA: 부제의 첫 글자는 대문자
    jour = demoji((m.get("container-title") or [""])[0]).replace("&amp;", "&")
    jour = jour.replace("Science of The Total Environment", "Science of the Total Environment")
    jour = jour.replace("Journal of the Royal Statistical Society Series A: Statistics in Society",
                        "Journal of the Royal Statistical Society: Series A (Statistics in Society)")   # 게재 당시의 공식 명칭
    vol, iss = m.get("volume") or FIX.get((m.get("DOI") or "").lower(), {}).get("volume", ""), m.get("issue", "")
    vol, iss = (vol or "").replace("-", "–"), (iss or "").replace("-", "–").replace("/", "–")      # 범위는 반각 줄표
    if iss and not re.fullmatch(r"[0-9]+(?:–[0-9]+)?", iss):
        iss = ""                                          # BMJ 의 "jul22 1" 같은 비숫자 호 표기는 적지 않는다
    page = (m.get("page") or m.get("article-number") or FIX.get((m.get("DOI") or "").lower(), {}).get("page", "")).replace("-", "–")
    if "–" in page and len(set(page.split("–"))) == 1:
        page = page.split("–")[0]                         # "d4002–d4002" 처럼 같은 값이 되풀이된 레코드
    advance = not vol and bool(re.fullmatch(r"1–\d+", page))      # 권이 없고 쪽이 1–N 인 온라인 선공개본
    if advance:
        page = ""
    elif page and "–" not in page:
        page = "Article " + page                          # APA 7: 쪽 범위가 아닌 논문번호
    s = f"{who} ({yr}). {title}{'' if title.endswith('?') or title.endswith('!') else '.'} *{jour}*"
    if vol:
        s += f", *{vol}*" + (f"({iss})" if iss else "")
    if page:
        s += f", {page}"
    s += "." + (" Advance online publication." if advance else "") + f" https://doi.org/{(m.get('DOI') or '').lower()}"
    return [f for f, _ in people], yr, s, people


apa_from.used_vanc = []


def main():
    t = open(SRC, encoding="utf-8").read()
    refs = re.findall(r"^\[(\d+)\] (.+)$", t.split("## References")[1], re.M)
    cache = json.load(open(CACHE, encoding="utf-8")) if os.path.exists(CACHE) else {}
    from docx import Document as _Doc
    _sup = os.path.join(WORK, "old", "Supplementary_material_numbered_20260920.docx")
    sup_vanc = {}
    for _p in _Doc(_sup).paragraphs:
        _m = re.match(r"^\[S[0-9]+\] (.+doi:(\S+?))[.]?$", _p.text.strip())
        if _m:
            sup_vanc[_m.group(2).lower()] = _m.group(1)
    have = {re.search(r"doi:(\S+)$", x[1].strip()).group(1).rstrip(".").lower() for x in refs if "doi:" in x[1]}
    for k, d in enumerate(EXTRA_DOIS):
        assert d in sup_vanc, f"보충자료 목록에 없는 DOI: {d}"
        if d not in have:
            refs.append((str(1001 + k), sup_vanc[d]))
    inc_map = json.load(open(os.path.join(BASE, "fulltext", "included_refs_map.json"), encoding="utf-8"))
    out, warn = [], []
    for num, s in refs:
        num = int(num); s = s.strip()
        man = next((v for k, v in MANUAL.items() if s.startswith(k)), None)
        if man:
            out.append({"num": num, "doi": "", "authors": man[0], "n_auth": len(man[0]), "year": man[1], "apa": man[2], "vanc": s})
            continue
        md = re.search(r"doi:(\S+)$", s)
        if not md:
            out.append({"num": num, "doi": "", "authors": None, "n_auth": 0, "year": "", "apa": "", "vanc": s})
            warn.append(f"[{num}] DOI 없음·직접 표기 필요: {s[:90]}")
            continue
        doi = md.group(1).rstrip(".").lower()
        if doi not in cache:
            m = get(doi)
            if m is None:
                warn.append(f"[{num}] Crossref 조회 실패: {doi}")
                out.append({"num": num, "doi": doi, "authors": None, "n_auth": 0, "year": "", "apa": "", "vanc": s})
                continue
            cache[doi] = {k: m.get(k) for k in ("author", "title", "container-title", "volume", "issue", "page", "article-number",
                                                "published-print", "published-online", "issued", "DOI", "type", "publisher", "editor")}
            json.dump(cache, open(CACHE, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            time.sleep(0.25)
        m = cache[doi]
        fam, yr, apa, people = apa_from(m, s)
        v = parse_vanc(s)
        # 교차 확인: 저자 성(앞 6명)·머리글자·연도·권·쪽
        k = len(v["family"])
        ini_cr = ["".join(re.findall(r"[A-ZÀ-Ž]", i)) for _, i in people[:k]]
        if doi in FIX and "first_author" in FIX[doi]:
            pass
        elif [f.lower() for f in fam[:k]] != [f.lower() for f in v["family"]] or (not v["etal"] and len(fam) != k):
            warn.append(f"[{num}] 저자 불일치 — 번호식: {', '.join(v['family'])}{' …' if v['etal'] else ''} | Crossref: {', '.join(fam[:8])}")
        elif ini_cr != v["ini"]:
            warn.append(f"[{num}] 머리글자 불일치 — 번호식: {v['ini']} | Crossref: {ini_cr}")
        if yr != v["year"]:
            warn.append(f"[{num}] 연도 불일치 — 번호식 {v['year']} | Crossref {yr}")
        if (m.get("volume") or "") != v["vol"]:
            warn.append(f"[{num}] 권 불일치 — 번호식 '{v['vol']}' | Crossref '{m.get('volume')}'")
        if m.get("type") not in ("journal-article",):
            warn.append(f"[{num}] 유형 {m.get('type')} — 서식 확인: {apa[:110]}")
        out.append({"num": num, "doi": doi, "authors": fam, "n_auth": len(fam), "year": yr, "apa": apa, "vanc": s,
                    "type": m.get("type"), "included": doi in {d.lower() for d in inc_map.values()}})
    json.dump(out, open(os.path.join(HERE, "refs_apa_raw.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(f"[서지] {len(out)}건 · Crossref {sum(1 for o in out if o['doi'])}건 · 직접 표기 {sum(1 for o in out if not o['doi'])}건 · 확인 필요 {len(warn)}건")
    for w in warn:
        print("  ⚠️", w)
    for u in apa_from.used_vanc:
        print("  ↪ 번호식 서지의 저자 사용:", u)


if __name__ == "__main__":
    main()
