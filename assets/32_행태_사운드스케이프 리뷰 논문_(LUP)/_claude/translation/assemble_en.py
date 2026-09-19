# -*- coding: utf-8 -*-
"""
Paper32 — 영문 번역 3단계: 번역 단위를 한글 정본의 같은 줄에 끼워 Manuscript_EN.md 를 만든다.

- 번역 대상이 아닌 줄(표·캡션·마커·참고문헌·부록·영문 문단)은 바이트 그대로 옮긴다.
- 한글 정본이 번역 시작 시점(units_ko.json 의 sha256)과 다르면 멈춘다.
- 한글이 든 md 주석(<!-- … -->, 빌더가 건너뛰는 작업 메모)은 영문본에서 뺀다.
- 보정 파일 translation/en_overrides.json(있으면)이 en_part_*.json 보다 우선한다 — 검토 반영은 여기에만 적는다.
"""
import os, re, json, glob, hashlib, sys

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
KO_MD = os.path.join(HERE, "..", "..", "01_논문작업", "Manuscript_KO.md")
EN_MD = os.path.join(HERE, "..", "..", "01_논문작업", "Manuscript_EN.md")
HANGUL = re.compile(r"[가-힣]")

meta = json.load(open(os.path.join(HERE, "units_ko.json"), encoding="utf-8"))
raw = open(KO_MD, encoding="utf-8").read()
if hashlib.sha256(raw.encode("utf-8")).hexdigest() != meta["sha256"]:
    raise SystemExit("⚠️ Manuscript_KO.md 가 번역 시작 시점과 다르다 — split_units.py 부터 다시")

en = {}
for p in sorted(glob.glob(os.path.join(HERE, "en_part_*.json"))):
    for r in json.load(open(p, encoding="utf-8")):
        en[r["id"]] = r["en"].strip()
ov_path = os.path.join(HERE, "en_overrides.json")
n_ov = 0
if os.path.exists(ov_path):
    for k, v in json.load(open(ov_path, encoding="utf-8")).items():
        en[k] = v.strip(); n_ov += 1
need = {u["id"] for u in meta["units"]}
miss = sorted(need - set(en))
if miss:
    raise SystemExit(f"⚠️ 번역이 없는 단위 {len(miss)}개: {miss[:10]}")

lines = raw.split("\n")
out, in_comment, dropped, _drop = [], False, 0, False
for i, ln in enumerate(lines):
    uid = f"U{i + 1:04d}"
    s = ln.strip()
    if in_comment or s.startswith("<!--"):
        # 여러 줄 주석 포함 — 한글이 든 주석은 통째로 뺀다(영문 주석은 남긴다)
        block_has_ko = bool(HANGUL.search(ln))
        if s.startswith("<!--"):
            j, blk = i, []
            while j < len(lines):
                blk.append(lines[j])
                if "-->" in lines[j]:
                    break
                j += 1
            block_has_ko = any(HANGUL.search(b) for b in blk)
            in_comment = "-->" not in ln
            _drop = block_has_ko
        elif "-->" in ln:
            in_comment = False
        if _drop:
            dropped += 1
            continue
        out.append(ln); continue
    if uid in need:
        lead = re.match(r"^\s*", ln).group(0)
        out.append(lead + en[uid]); continue
    if s.startswith("**Draft**"):
        out.append("**Draft**: 2026-09-19 (English translation of the Korean master) · corpus 113 studies"); continue
    out.append(ln)

text = "\n".join(out)
text = re.sub(r"\n{3,}", "\n\n", text)            # 주석을 뺀 자리에 생긴 빈 줄 3개 이상은 2개로
open(EN_MD, "w", encoding="utf-8", newline="").write(text)
left = [(k + 1, l[:60]) for k, l in enumerate(text.split("\n")) if HANGUL.search(l)]
print(f"[저장] Manuscript_EN.md · 번역 단위 {len(need)}개(보정 {n_ov}) · 뺀 주석 줄 {dropped} · 남은 한글 줄 {len(left)}")
for k, l in left[:10]:
    print("   ", k, l)
