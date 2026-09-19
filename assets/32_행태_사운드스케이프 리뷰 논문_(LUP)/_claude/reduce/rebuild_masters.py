# -*- coding: utf-8 -*-
"""
Paper32 — 분량 절감 2단계: 축약 결과(reduce/cond_<k>.json, 한·영 짝 문단)로 정본(KO)과 영문 번역 단위를 다시 만든다.

1) 정본의 각 절에서 한글 문단 구간을 축약된 한글 문단으로 바꾼다(표·캡션·마커는 그 자리 그대로).
2) split_units.py → 새 단위 ID. 절 안의 순서대로 축약 영문을 대응시켜 translation/en_part_1.json 하나로 쓴다
   (전체판의 en_part_*·en_overrides 는 translation/full_version/ 에 보관돼 있다).
3) assemble_en.py → verify_en_sync.py 는 호출자가 이어서 돌린다.
사용: python reduce/rebuild_masters.py
"""
import os, re, sys, json, glob, subprocess

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
TR = os.path.join(BASE, "translation")
KO_MD = os.path.join(BASE, "..", "01_논문작업", "Manuscript_KO.md")
HANGUL = re.compile(r"[가-힣]")

SRC_DIR = os.path.join(HERE, sys.argv[1]) if len(sys.argv) > 1 else HERE      # 2차 축약: python rebuild_masters.py pass2
# 현재 단위의 한글 → 영문(축약 결과가 없는 절은 이것을 이어받는다)
prev = {}
if os.path.exists(os.path.join(TR, "units_ko.json")) and glob.glob(os.path.join(TR, "en_part_*.json")):
    _en = {}
    for _p in sorted(glob.glob(os.path.join(TR, "en_part_*.json"))):
        for _r in json.load(open(_p, encoding="utf-8")):
            _en[_r["id"]] = _r["en"]
    _ov = os.path.join(TR, "en_overrides.json")
    if os.path.exists(_ov):
        _en.update(json.load(open(_ov, encoding="utf-8")))
    for _u in json.load(open(os.path.join(TR, "units_ko.json"), encoding="utf-8"))["units"]:
        if _u["id"] in _en:
            prev[_u["text"].strip()] = _en[_u["id"]]
cond = {}
for p in sorted(glob.glob(os.path.join(SRC_DIR, "cond_[0-9].json"))):
    for s in json.load(open(p, encoding="utf-8")):
        assert s["section"] not in cond, s["section"]
        cond[s["section"]] = s["paras"]
print(f"[축약 결과] {len(cond)}개 절")

lines = open(KO_MD, encoding="utf-8").read().split("\n")


def is_unit(s):
    s = s.strip()
    return bool(s) and bool(HANGUL.search(s)) and not s.startswith(("|", "<!--", "**Draft**", "#"))


out, i, n = [], 0, len(lines)
section, done = None, set()
while i < n:
    ln = lines[i]; s = ln.strip()
    if s.startswith("## References"):
        out += lines[i:]; break
    if re.match(r"^#{1,3} ", s):
        section = s; out.append(ln); i += 1; continue
    if section in cond and section not in done and is_unit(ln):
        # 이 절의 한글 문단 구간(빈 줄로 이어진 연속 구간)을 통째로 바꾼다
        j = i; last = i
        while j < n:
            sj = lines[j].strip()
            if not sj:
                j += 1; continue
            if is_unit(lines[j]):
                last = j; j += 1; continue
            if section == "## Declarations":
                break
            break
        if section == "## Declarations":
            last = i                                   # 선언부는 한글 문장 한 줄만 교체
        paras = [p["ko"].strip() for p in cond[section]]
        block = []
        for k, para in enumerate(paras):
            block.append(para)
            if k < len(paras) - 1:
                block.append("")
        out += block
        done.add(section)
        i = last + 1
        continue
    out.append(ln); i += 1

missing = [s for s in cond if s not in done]
if missing:
    raise SystemExit(f"⚠️ 정본에서 찾지 못한 절: {missing}")
# 축약 대상이 아닌데 한글 문단이 남은 절이 있는가
left = {}
sec = None
for ln in out:
    s = ln.strip()
    if s.startswith("## References"):
        break
    if re.match(r"^#{1,3} ", s):
        sec = s
    elif is_unit(ln) and sec not in cond:
        left[sec] = left.get(sec, 0) + 1
if left and not prev:
    print("   ⚠️ 축약 결과가 없는 절의 한글 문단:", left)
open(KO_MD, "w", encoding="utf-8", newline="").write("\n".join(out))
print(f"[정본] {n} → {len(out)}줄")

# 새 단위
subprocess.run([sys.executable, os.path.join(TR, "split_units.py")], check=True)
units = json.load(open(os.path.join(TR, "units_ko.json"), encoding="utf-8"))["units"]
by_sec = {}
for u in units:
    by_sec.setdefault(u["section"], []).append(u)
en_out = []
for secname, us in by_sec.items():
    paras = cond.get(secname)
    if paras is None:
        for u in us:
            if u["text"].strip() not in prev:
                raise SystemExit(f"⚠️ 영문 짝이 없는 단위: {secname} {u['id']}")
            en_out.append({"id": u["id"], "en": prev[u["text"].strip()]})
        continue
    if len(paras) != len(us):
        raise SystemExit(f"⚠️ 문단 수 불일치 {secname}: 정본 {len(us)} ↔ 축약 {len(paras)}")
    for u, p in zip(us, paras):
        assert u["text"].strip() == p["ko"].strip(), (secname, u["id"])
        en_out.append({"id": u["id"], "en": p["en"].strip()})
for p in glob.glob(os.path.join(TR, "en_part_*.json")):
    os.remove(p)
ov = os.path.join(TR, "en_overrides.json")
if os.path.exists(ov):
    os.remove(ov)
json.dump(en_out, open(os.path.join(TR, "en_part_1.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(f"[영문 단위] {len(en_out)}개 → translation/en_part_1.json (전체판은 translation/full_version/)")
