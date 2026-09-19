# -*- coding: utf-8 -*-
"""
Paper32 — 영문 번역 검토 반영: 검토 JSON([{id, old, new, …}])의 국소 치환을 en_overrides.json 에 누적한다.

사용: python apply_edits.py <review.json> [--skip U0409,U0123:3] [--only A]
  - old 가 해당 단위의 현재 영문에 정확히 1회 있어야 적용한다(아니면 건너뛰고 보고).
  - old → new 에서 숫자·인용 토큰·통계 기호가 달라지면 적용하지 않는다.
  - 긴 대시·한글이 든 new 는 적용하지 않는다.
  - 적용 기록은 translation/edits_log.md 에 덧붙인다.
"""
import os, re, sys, json, glob, collections, datetime

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
NUM = re.compile(r"(?<![A-Za-z])[+\-−]?\d[\d,]*(?:\.\d+)?%?")
CITE = re.compile(r"\[\d+(?:,\s?\d+)*\]")
STAT = re.compile(r"\*[A-Za-zτ]{1,2}\*[²]?")
HANGUL = re.compile(r"[가-힣]")

src = sys.argv[1]
skip = set()
if "--skip" in sys.argv:
    skip = set(sys.argv[sys.argv.index("--skip") + 1].split(","))

cur = {}
for p in sorted(glob.glob(os.path.join(HERE, "en_part_*.json"))):
    for r in json.load(open(p, encoding="utf-8")):
        cur[r["id"]] = r["en"]
ov_path = os.path.join(HERE, "en_overrides.json")
ov = json.load(open(ov_path, encoding="utf-8")) if os.path.exists(ov_path) else {}
cur.update(ov)

edits = json.load(open(src, encoding="utf-8"))
applied, skipped = [], []
for n, e in enumerate(edits, 1):
    uid, old, new = e["id"], e["old"], e["new"]
    key = f"{uid}:{n}"
    if uid in skip or key in skip:
        skipped.append((key, "저자 방침으로 제외", old[:60])); continue
    if uid not in cur:
        skipped.append((key, "단위 없음", old[:60])); continue
    if cur[uid].count(old) != 1:
        skipped.append((key, f"old {cur[uid].count(old)}회(앞선 수정과 겹침)", old[:60])); continue
    sig = lambda s: (collections.Counter(x.replace("−", "-") for x in NUM.findall(CITE.sub(" ", s))),
                     collections.Counter(c.replace(" ", "") for c in CITE.findall(s)), collections.Counter(STAT.findall(s)))
    if sig(old) != sig(new):
        skipped.append((key, "숫자·인용·기호가 달라짐", old[:60])); continue
    if "—" in new or HANGUL.search(new):
        skipped.append((key, "긴 대시 또는 한글", old[:60])); continue
    cur[uid] = cur[uid].replace(old, new)
    ov[uid] = cur[uid]
    applied.append((key, e.get("type", ""), old, new))

json.dump(ov, open(ov_path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
with open(os.path.join(HERE, "edits_log.md"), "a", encoding="utf-8", newline="") as f:
    f.write(f"\n## {ts} · {os.path.basename(src)} — 적용 {len(applied)} · 제외 {len(skipped)}\n\n")
    for key, typ, old, new in applied:
        f.write(f"- ✅ {key} [{typ}] `{old[:110]}` → `{new[:110]}`\n")
    for key, why, old in skipped:
        f.write(f"- ⊘ {key} {why}: `{old}`\n")
print(f"[적용] {len(applied)}건 · [제외] {len(skipped)}건 · 보정 단위 {len(ov)}개")
for key, why, old in skipped:
    print("   ⊘", key, why, "|", old)
