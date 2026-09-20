# -*- coding: utf-8 -*-
"""
Paper32 — 영문본 기계 대조 (KO 정본 ↔ Manuscript_EN.md)

영문본은 한글 정본에서 파생되므로, 수치를 다시 계산하지 않고 **단위(문단)별 동치**를 본다.
  ① 숫자 다중집합(정수·소수·%·부호) ② 인용: 저자–연도(APA) — 단위마다 저자 성의 다중집합이 같아야 한다(연도는 ①이 본다) ③ 통계 기호 표기(*g* 등) ④ Fig./Table/Appendix 참조
  ⑤ 전역: 한글 잔존 · 긴 대시 · 금지 표현 · AI 언급 위치 ⑥ 번역 대상이 아닌 줄이 바이트 동일한가
  ⑦ 단어 수(초록·절별·표·참고문헌) → translation/wordcount_en.md
사용: python verify_en_sync.py            (불일치가 있으면 exit 1)
"""
import os, re, sys, json, collections

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
TR = os.path.join(BASE, "translation")
KO_MD = os.path.join(BASE, "..", "01_논문작업", "Manuscript_KO.md")
EN_MD = os.path.join(BASE, "..", "01_논문작업", "Manuscript_EN.md")
HANGUL = re.compile(r"[가-힣]")
NUM = re.compile(r"(?<![A-Za-z])[+\-]?\d[\d,]*(?:\.\d+)?%?")
CITE = re.compile(r"\[\d+(?:,\s?\d+)*\]")
# APA 변환(2026-09-20) 뒤: 참고문헌의 저자 성(apa/refs_apa.json)이 본문에 나온 횟수를 단위별로 맞춘다
_REFS = os.path.join(BASE, "apa", "refs_apa.json")
SURNAMES = sorted({a for r in json.load(open(_REFS, encoding="utf-8")) for a in r["authors"][:6]} if os.path.exists(_REFS) else [],
                  key=len, reverse=True)
SURNAME_RE = re.compile(r"(?<![A-Za-zÀ-ž])(" + "|".join(re.escape(x) for x in SURNAMES) + r")(?![A-Za-zÀ-ž])") if SURNAMES else None
STAT = re.compile(r"\*[A-Za-zτ]{1,2}\*[²]?")
REF = re.compile(r"(?:Fig\.|Table|Appendix|Supplementary Material|보충자료)\s?[A-Z]?\d*[a-c]?")
MONTHS = r"(?:January|February|March|April|May|June|July|August|September|October|November|December)"
BANNED = ["—", " – ", "Notably", "Importantly", "crucial", "delve", "underscore", "pivotal", "shed light", "paves the way",
          "worth noting", "study–domain record", "confidence grading", "low-quality stud", "high-quality stud",
          "bidirectional relationship", "In conclusion,", "plays a key role", "plays a vital role"]
AI_PAT = re.compile(r"\bAI\b|artificial intelligence|language model|Claude|machine-assisted|automated tool", re.I)


def norm_nums(text, ko):
    t = text.replace("−", "-")                                  # 유니코드 빼기 기호 → 하이픈(부호 비교용)
    if ko:
        t = re.sub(r"(\d{1,2})월", "", t)                    # 8월 → August (영문에는 숫자가 없다)
        t = re.sub(r"\d차", "", t)                             # 1차 선별 → screened first
        t = re.sub(r"(\d+)\s?(?:절)", r"\1", t)
    else:
        t = re.sub(r"\b(\d{1,2}) " + MONTHS, r"\1", t)
        t = re.sub(r"\bzero\b", "0", t)                        # "0을 배제" ↔ "excluded zero"(표현 뱅크 확정 표기)
    t = CITE.sub(" ", t)                                       # 인용 번호는 따로 본다
    toks = [x.rstrip(",") for x in NUM.findall(t)]
    toks = [x.replace(",", "") for x in toks]
    return collections.Counter(toks)


def main():
    ko_lines = open(KO_MD, encoding="utf-8").read().split("\n")
    en_text = open(EN_MD, encoding="utf-8").read()
    units = json.load(open(os.path.join(TR, "units_ko.json"), encoding="utf-8"))["units"]
    en = {}
    import glob
    for p in sorted(glob.glob(os.path.join(TR, "en_part_*.json"))):
        for r in json.load(open(p, encoding="utf-8")):
            en[r["id"]] = r["en"]
    ov = os.path.join(TR, "en_overrides.json")
    if os.path.exists(ov):
        en.update(json.load(open(ov, encoding="utf-8")))

    problems = []
    for u in units:
        k, e = u["text"], en.get(u["id"], "")
        tag = f"{u['id']} [{u['section'][:28]}]"
        if not e:
            problems.append(f"{tag} 번역 없음"); continue
        nk, ne = norm_nums(k, True), norm_nums(e, False)
        if nk != ne:
            # 영어 관행: 10 이하의 개수는 낱말로 쓴다(three studies). KO 의 숫자가 EN 에서 낱말로 나오면 일치로 본다.
            WORDS = {"1": "one", "2": "two", "3": "three", "4": "four", "5": "five", "6": "six", "7": "seven",
                     "8": "eight", "9": "nine", "10": "ten", "11": "eleven", "12": "twelve"}
            miss = (nk - ne)
            for tok in list(miss.elements()):
                w = WORDS.get(tok)
                if w and len(re.findall(rf"\b{w}\b", e, re.I)) >= 1:
                    miss[tok] -= 1
            miss = list((+miss).elements()); extra = list((ne - nk).elements())
            if miss or extra:
                problems.append(f"{tag} 숫자: EN 에 없음 {miss} · EN 에만 {extra}")
        if SURNAME_RE is not None:
            nk, ne = collections.Counter(SURNAME_RE.findall(k)), collections.Counter(SURNAME_RE.findall(e))
            if nk != ne:
                problems.append(f"{tag} 인용 저자: EN 에 없음 {list((nk - ne).elements())} · EN 에만 {list((ne - nk).elements())}")
        ck, ce = collections.Counter(c.replace(" ", "") for c in CITE.findall(k)), collections.Counter(c.replace(" ", "") for c in CITE.findall(e))
        if ck != ce:
            problems.append(f"{tag} 인용: EN 에 없음 {list((ck - ce).elements())} · EN 에만 {list((ce - ck).elements())}")
        sk, se = collections.Counter(STAT.findall(k)), collections.Counter(STAT.findall(e))
        if sk != se:
            problems.append(f"{tag} 통계 기호: KO {dict(sk)} ↔ EN {dict(se)}")
        # "보충자료(Table S1)" ↔ "Supplementary Table S1" 은 같은 참조다(2026-09-19 보충자료 축소 뒤 표기)
        k_ref = k.replace("보충자료(Table S", "Table S")
        e_ref = e.replace("Supplementary Table S", "Table S")
        rk = collections.Counter(x.replace("보충자료", "Supplementary Material").replace(" ", "") for x in REF.findall(k_ref))
        re_ = collections.Counter(x.replace(" ", "") for x in REF.findall(e_ref))
        if rk != re_:
            problems.append(f"{tag} 그림·표 참조: KO {dict(rk)} ↔ EN {dict(re_)}")
        if HANGUL.search(e):
            problems.append(f"{tag} 한글 잔존")
        if e.count("\n"):
            problems.append(f"{tag} 문단 안 줄바꿈")

    # 전역
    en_lines = en_text.split("\n")
    for i, l in enumerate(en_lines, 1):
        if HANGUL.search(l):
            problems.append(f"EN 줄 {i} 한글 잔존: {l[:50]}")
    body = en_text.split("## References")[0]
    for b in BANNED:
        for m in re.finditer(re.escape(b), body):
            ctx = body[max(0, m.start() - 40):m.end() + 40].replace("\n", " ")
            if b in ("—", " – ") and ctx.strip().startswith("|"):
                continue
            if b == " – " and "Writing – " in ctx:          # CRediT 의 공식 역할명(Writing – original draft / review & editing)
                continue
            line = body[:m.start()].count("\n") + 1
            if body.split("\n")[line - 1].lstrip().startswith("|"):
                continue                                         # 표 셀의 자리표시는 정본과 동일
            problems.append(f"금지 표현 '{b.strip()}' (EN 줄 {line}): …{ctx}…")
    ai = [(i, l) for i, l in enumerate(body.split("\n"), 1) if AI_PAT.search(l)]
    ai_ok = [x for x in ai if "verified AI-assisted outputs" in x[1] or "Declaration of generative AI" in x[1] or "During the preparation of this work" in x[1]]
    for i, l in ai:
        if (i, l) not in ai_ok:
            problems.append(f"AI 언급 위치 확인 (EN 줄 {i}): {l[:90]}")

    # 번역 대상이 아닌 줄은 정본과 같아야 한다
    ko_keep = [l for i, l in enumerate(ko_lines) if f"U{i + 1:04d}" not in {u['id'] for u in units}
               and l.strip() and not HANGUL.search(l)]
    en_set = collections.Counter(en_lines)
    lost = [l[:70] for l in ko_keep if en_set[l] == 0]
    if lost:
        problems.append(f"정본의 영문 줄 {len(lost)}개가 영문본에 없다(예: {lost[:3]})")

    # 단어 수
    def words(s):
        s = re.sub(r"<<[^>]+>>|\*\*|\*|\|", " ", s)
        return len(re.findall(r"[A-Za-z0-9][A-Za-z0-9'’\-.,%+]*", s))
    sec, acc = "front", collections.OrderedDict()
    tab = refs = 0
    in_refs = False
    for l in en_lines:
        s = l.strip()
        if s.startswith("## "):
            sec = s[3:]; in_refs = s.startswith("## References") or s.startswith("## Appendix")
        if not s or s.startswith("#") or s.startswith("<<") or s.startswith("---"):
            continue
        if s.startswith("|"):
            if not re.match(r"^\|[-| ]+\|$", s):
                acc.setdefault(sec + " (tables)", 0); acc[sec + " (tables)"] += words(s)
            continue
        acc.setdefault(sec, 0); acc[sec] += words(s)
    total = sum(acc.values())
    L = ["# Word count — Manuscript_EN.md", "", "| Section | Words |", "|---|---:|"]
    L += [f"| {k} | {v:,} |" for k, v in acc.items()]
    L += [f"| **Total (all text incl. tables, references, appendices)** | **{total:,}** |", "",
          "LUP review article limit: 6,000–10,000 words including references and tables; abstract ≤ 250 words."]
    open(os.path.join(TR, "wordcount_en.md"), "w", encoding="utf-8", newline="").write("\n".join(L) + "\n")
    print("\n".join(L[2:]))

    print(f"\n[대조] 단위 {len(units)}개 · 문제 {len(problems)}건")
    for p in problems:
        print("  ⚠️", p)
    if problems:
        sys.exit(1)
    print("  ✅ 숫자·인용·기호·참조 일치 · 한글 0 · 금지 표현 0 · AI 언급 위치 정상")


if __name__ == "__main__":
    main()
