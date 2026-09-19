# -*- coding: utf-8 -*-
"""
Paper32 — 영문 번역 1단계: 한글 정본을 줄(문단) 단위로 쪼개 번역 대상만 뽑는다.

입력 : 01_논문작업/Manuscript_KO.md  (한 줄 = 한 문단)
출력 : translation/units_ko.json   — {"sha256":…, "units":[{id, line, section, text}]}  한글이 든 줄만
       translation/src_<k>.json    — 배치별 번역 입력(앞뒤 문맥 제목 포함)
규칙 : 표 행·캡션·마커·참고문헌·부록·영문 문단은 번역하지 않는다(조립 때 그대로 옮긴다).
       머리말의 작업용 메타 줄(**Draft** …)은 조립 단계에서 영문으로 바꾼다 — 번역 대상 아님.
"""
import os, re, json, hashlib, sys

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
MS = os.path.join(HERE, "..", "..", "01_논문작업", "Manuscript_KO.md")
KO = re.compile(r"[가-힣]")

raw = open(MS, encoding="utf-8").read()
sha = hashlib.sha256(raw.encode("utf-8")).hexdigest()
lines = raw.split("\n")

# 배치 경계(절 제목 접두어 → 배치 번호)
def batch_of(section):
    s = section
    if s.startswith("## Abstract") or s.startswith("## 1.") or s.startswith("### 1."):
        return 1
    if any(s.startswith(f"### 2.{i} ") for i in range(1, 7)) or s.startswith("## 2."):
        return 2
    if any(s.startswith(f"### 2.{i} ") for i in (7, 8, 9)):
        return 3
    if s.startswith("## 3.") or s.startswith("### 3."):
        return 4
    if any(s.startswith(f"### 4.{i} ") for i in (1, 2, 3, 4)) or s.startswith("## 4."):
        return 5
    return 6          # 4.5~4.7 · 5장 · 선언부

units, section, h2 = [], "front", "front"
for i, ln in enumerate(lines):
    s = ln.strip()
    if s.startswith("## References"):
        break                                   # 참고문헌·부록은 이미 영문
    if re.match(r"^#{1,3} ", s):
        section = s
        continue
    if not s or not KO.search(s):
        continue
    if s.startswith("|") or s.startswith("<!--") or s.startswith("**Draft**"):
        if s.startswith("|"):
            raise SystemExit(f"⚠️ 표 행에 한글이 있다(줄 {i + 1}) — 표는 영문이어야 한다")
        continue
    units.append({"id": f"U{i + 1:04d}", "line": i + 1, "section": section, "batch": batch_of(section), "text": ln})

out = {"sha256": sha, "source": "Manuscript_KO.md", "n_units": len(units), "units": units}
json.dump(out, open(os.path.join(HERE, "units_ko.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
for k in range(1, 7):
    part = [u for u in units if u["batch"] == k]
    json.dump(part, open(os.path.join(HERE, f"src_{k}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    secs = []
    for u in part:
        if u["section"] not in secs:
            secs.append(u["section"])
    print(f"배치 {k}: {len(part):2d}단위 · 한글 {sum(len(KO.findall(u['text'])) for u in part):5d}자 · {secs[0][:40]} … {secs[-1][:40]}")
print(f"[저장] units_ko.json · {len(units)}단위 · sha256 {sha[:12]}")
