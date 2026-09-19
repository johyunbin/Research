# -*- coding: utf-8 -*-
"""
Paper32 — 참고문헌 재번호를 한글 정본과 영문 단위에 함께 적용한다.

1) insert_citations.py 를 정본(KO)에 돌린다 — 본문 첫 등장 순으로 재번호, 인용되지 않은 서지는 목록에서 빠지고,
   `{{p88}}`·`{{#12,p88}}` 같은 신규 토큰(fulltext/citation_pool_manual.json 의 확인된 서지)은 번호를 받는다.
2) 재번호 전·후 참고문헌 문자열을 대조해 구번호 → 신번호, 풀 키 → 신번호 표를 만든다.
3) translation/en_part_*.json · en_overrides.json 의 같은 토큰을 같은 표로 바꾼다(대괄호 안은 오름차순).
"""
import os, re, sys, json, glob, subprocess

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
TR = os.path.join(BASE, "translation")
KO_MD = os.path.join(BASE, "..", "01_논문작업", "Manuscript_KO.md")
REF = re.compile(r"^\[(\d+)\] (.+)$", re.M)
TOK = re.compile(r"\[\d+(?:,\s?\d+)*\]|\{\{#?[A-Za-z0-9_]+(?:,#?[A-Za-z0-9_]+)*\}\}")


def reflist(text):
    return {int(n): s.strip() for n, s in REF.findall(text.split("## References")[1])}


before = reflist(open(KO_MD, encoding="utf-8").read())
r = subprocess.run([sys.executable, os.path.join(BASE, "insert_citations.py")], capture_output=True, text=True, encoding="utf-8")
print("\n".join(l for l in r.stdout.split("\n") if l.startswith("[")))
if r.returncode != 0:
    print(r.stdout[-1500:], r.stderr[-1500:]); raise SystemExit("⚠️ insert_citations.py 실패")
after = reflist(open(KO_MD, encoding="utf-8").read())
inv = {s: n for n, s in after.items()}
mapping = {o: inv[s] for o, s in before.items() if s in inv}
pool_path = os.path.join(BASE, "fulltext", "citation_pool_manual.json")
pool = json.load(open(pool_path, encoding="utf-8")) if os.path.exists(pool_path) else {}
keymap = {k: inv[re.sub(r"\s+", " ", s).replace("?.", "?").strip()] for k, s in pool.items()
          if re.sub(r"\s+", " ", s).replace("?.", "?").strip() in inv}
dropped = sorted(o for o in before if o not in mapping)
print(f"[재번호] 서지 {len(before)} → {len(after)}건 · 빠진 서지 {len(dropped)}건 · 번호가 바뀐 서지 {sum(1 for o, n in mapping.items() if o != n)}건 · 풀에서 들어온 서지 {len(keymap)}건")
assert sorted(after) == list(range(1, len(after) + 1))


def remap(text):
    def f(m):
        tok = m.group()
        items = tok[1:-1].replace(" ", "").split(",") if tok.startswith("[") else ["#" + x[1:] if x.startswith("#") else x for x in tok[2:-2].split(",")]
        out = []
        for it in items:
            if it.startswith("#") or it.isdigit():
                n = int(it.lstrip("#"))
                if n not in mapping:
                    raise SystemExit(f"⚠️ 영문 단위에 목록에서 빠진 서지 번호가 있다: {n} — {text[max(0, m.start() - 60):m.end() + 20]}")
                out.append(mapping[n])
            else:
                if it not in keymap:
                    raise SystemExit(f"⚠️ 영문 단위의 토큰 {it} 이 정본에서 번호를 받지 못했다(한글 쪽에 같은 토큰이 있는지 확인)")
                out.append(keymap[it])
        return "[" + ",".join(str(x) for x in sorted(set(out))) + "]"
    return TOK.sub(f, text)


for p in sorted(glob.glob(os.path.join(TR, "en_part_*.json"))):
    data = json.load(open(p, encoding="utf-8"))
    for u in data:
        u["en"] = remap(u["en"])
    json.dump(data, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
ov = os.path.join(TR, "en_overrides.json")
if os.path.exists(ov):
    d = {k: remap(v) for k, v in json.load(open(ov, encoding="utf-8")).items()}
    json.dump(d, open(ov, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
json.dump({"old_to_new": {str(k): v for k, v in mapping.items()}, "pool_key_to_new": keymap},
          open(os.path.join(HERE, "refnum_old_to_new.json"), "w", encoding="utf-8"), indent=1)
print("[영문 단위] 인용 번호 갱신 완료 → split_units.py · assemble_en.py · verify_en_sync.py 순으로 재실행")
