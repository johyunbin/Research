# -*- coding: utf-8 -*-
"""
Paper32 — 한·영 짝 수정 적용기 (재작성본 게이트 반영용)

입력 JSON: [{id, type, severity, en_old, en_new, ko_old, ko_new, reason}]
  - 한글 정본(Manuscript_KO.md 의 해당 줄)과 영문 단위(translation/en_part_1.json)를 함께 고친다.
  - old 문자열이 해당 단위에 정확히 1회 있어야 하고, 고친 뒤 그 문단의 한·영 숫자·인용 토큰 다중집합이 같아야 적용한다.
사용: python rewrite/apply_paired_edits.py rewrite/gate_edits.json [--skip 3,7] [--only-types fact,hedge,trim]
"""
import os, re, sys, json, collections

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
KO_MD = os.path.join(BASE, "..", "01_논문작업", "Manuscript_KO.md")
ENP = os.path.join(BASE, "translation", "en_part_1.json")
UNITS = os.path.join(BASE, "translation", "units_ko.json")
NUM = re.compile(r"(?<![A-Za-z])[+\-]?\d[\d,]*(?:\.\d+)?%?")
CITE = re.compile(r"\[\d+(?:,\s?\d+)*\]")
HANGUL = re.compile(r"[가-힣]")
MONTHS = r"(?:January|February|March|April|May|June|July|August|September|October|November|December)"
WORDS = {"0": "zero", "1": "one", "2": "two", "3": "three", "4": "four", "5": "five", "6": "six", "7": "seven",
         "8": "eight", "9": "nine", "10": "ten", "11": "eleven", "12": "twelve"}


def nums(text, ko):
    t = text.replace("−", "-")
    if ko:
        t = re.sub(r"(\d{1,2})월", "", t); t = re.sub(r"\d차", "", t)
    else:
        t = re.sub(r"\b(\d{1,2}) " + MONTHS, r"\1", t); t = re.sub(r"\bzero\b", "0", t)
    t = CITE.sub(" ", t)
    return collections.Counter(x.rstrip(",").replace(",", "") for x in NUM.findall(t))


def same(ko, en):
    a, b = nums(ko, True), nums(en, False)
    miss = a - b
    for tok in list(miss.elements()):
        w = WORDS.get(tok)
        if w and re.search(rf"\b{w}\b", en, re.I):
            miss[tok] -= 1
    ck = collections.Counter(c.replace(" ", "") for c in CITE.findall(ko))
    ce = collections.Counter(c.replace(" ", "") for c in CITE.findall(en))
    return not list((+miss).elements()) and not list((b - a).elements()) and ck == ce


src = sys.argv[1]
skip = set(sys.argv[sys.argv.index("--skip") + 1].split(",")) if "--skip" in sys.argv else set()
only = set(sys.argv[sys.argv.index("--only-types") + 1].split(",")) if "--only-types" in sys.argv else None

units = {u["id"]: u for u in json.load(open(UNITS, encoding="utf-8"))["units"]}
en = json.load(open(ENP, encoding="utf-8")); en_by = {x["id"]: x for x in en}
lines = open(KO_MD, encoding="utf-8").read().split("\n")
ko_cur = {uid: lines[u["line"] - 1] for uid, u in units.items()}
for uid, u in units.items():
    assert ko_cur[uid] == u["text"], f"정본이 units_ko.json 과 다르다({uid}) — split_units.py 부터"

applied, skipped = [], []
for n, e in enumerate(json.load(open(src, encoding="utf-8")), 1):
    uid = e["id"]; key = str(n)
    if key in skip or (only and e.get("type") not in only):
        skipped.append((key, uid, "제외 지정")); continue
    if uid not in units:
        skipped.append((key, uid, "단위 없음")); continue
    k, x = ko_cur[uid], en_by[uid]["en"]
    ko_old, ko_new = e.get("ko_old", ""), e.get("ko_new", "")          # ko_old 가 없으면 영문만 고친다(문법·문체 수정)
    if (ko_old and k.count(ko_old) != 1) or x.count(e["en_old"]) != 1:
        skipped.append((key, uid, f"old 불일치(ko {k.count(ko_old) if ko_old else '-'}·en {x.count(e['en_old'])})")); continue
    k2, x2 = (k.replace(ko_old, ko_new) if ko_old else k), x.replace(e["en_old"], e["en_new"])
    k2, x2 = re.sub(r"  +", " ", k2).strip(), re.sub(r"  +", " ", x2).strip()
    if "—" in x2 or HANGUL.search(x2) or not same(k2, x2):
        skipped.append((key, uid, "수정 뒤 한·영 숫자·인용 불일치 또는 금지 문자")); continue
    ko_cur[uid], en_by[uid]["en"] = k2, x2
    applied.append((key, uid, e.get("type", ""), e.get("severity", ""), e.get("reason", "")[:70]))

for uid, u in units.items():
    lines[u["line"] - 1] = ko_cur[uid]
open(KO_MD, "w", encoding="utf-8", newline="").write("\n".join(lines))
json.dump(en, open(ENP, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(f"[적용] {len(applied)}건 · [제외] {len(skipped)}건")
for a in applied:
    print("  ✅", *a)
for s in skipped:
    print("  ⊘", *s)
