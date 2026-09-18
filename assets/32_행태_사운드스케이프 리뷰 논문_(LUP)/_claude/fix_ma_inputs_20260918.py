# -*- coding: utf-8 -*-
"""
Paper32 — 최종 검토 수치 재검증(numeric_check_20260918.md) 반영: 메타분석 입력 2건 정정 (2026-09-18)

① 532 Franěk et al. (2019): 원문 §Participants 에 조건별 인원이 명시돼 있다 — Exp1 새소리 27·도시소음 31·실외 29(N=87),
   Exp2 새소리 19·도시소음 24·실외 22(N=65). 8월 입력은 "군당 n 미보고 → 균등분할(29/29·22/22)"로 잘못 기재됐다.
   → n·g·var·se 를 원문 값으로 재계산(hedges_g = ma_v2.hedges_g), '⑤ 가정 의존 입력 제외' 민감도에서 532 는 대상이 아니게 된다.
② 14 Moser (1988): Table 2 분석 표본 n — 2×2(Ro vs R+) 셀 합은 Ro 100 + R+ 150 = 250 (effect_sizes_all.csv Table 4 cell counts;
   d=0.4323·var=0.02324 도 이 250 에서 재현됨). 종전 표기 150(조건당 75 가정)은 오기.
③ 532 Table 2 n = 27+31+19+24 = 101 (종전 102).
파이프라인 재실행은 별도 Bash 에서(ma_v2 → ma_sensitivity_v2 → ma_supplementary_analyses → ma_update_effects → fig_data →
make_figures → build_ma_char_table → build_ma_sensitivity_table).
"""
import csv, os, re, shutil, sys

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
from ma_v2 import hedges_g   # noqa: E402

FT = os.path.join(BASE, "fulltext")
MA = os.path.join(FT, "ma")


def patch(path, a, b, n=1):
    s = open(path, encoding="utf-8").read()
    if s.count(a) != n:
        sys.exit(f"STOP {os.path.basename(path)} count={s.count(a)}: {a[:70]}")
    open(path, "w", encoding="utf-8", newline="").write(s.replace(a, b))


# ── ① ma_walking_input.csv 532 두 행 ───────────────────────────────
p = os.path.join(MA, "ma_walking_input.csv")
shutil.copy(p, p + ".bak_20260918")
rows = list(csv.DictReader(open(p, encoding="utf-8-sig")))
fixed = 0
NEW = {"Franek 2019 Exp1": (27, 31, "Exp1 fall N=87: birdsong 27 · city noise 31 · real outdoor 29 (§Participants, 2026-09-18 원문 확인)"),
       "Franek 2019 Exp2": (19, 24, "Exp2 spring N=65: birdsong 19 · city noise 24 · real outdoor 22 (§Participants; F2,62=3.290, p=.044)")}
for r in rows:
    if r["no"] == "532" and r["label"] in NEW:
        n1, n2, src = NEW[r["label"]]
        g, v = hedges_g(float(r["m_pos"]), float(r["sd_pos"]), n1, float(r["m_neg"]), float(r["sd_neg"]), n2)
        r.update(n_pos=str(n1), n_neg=str(n2), g=f"{g:.4f}", var=f"{v:.5f}", se=f"{v ** 0.5:.4f}", source=src,
                 note="군당 n 원문 보고 — 8월 균등분할 기재는 오류(2026-09-18 정정, numeric_check ③)")
        fixed += 1
        print("532", r["label"], n1, n2, r["g"], r["var"])
assert fixed == 2
with open(p, "w", newline="", encoding="utf-8-sig") as f:
    w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
    w.writeheader(); w.writerows(rows)

# ── 민감도 ⑤: 532 는 더 이상 가정 의존 입력이 아니다 ─────────────────────
patch(os.path.join(BASE, "ma_sensitivity_v2.py"),
      '    L.append(line("⑤ MA1 −532(균등분할 가정)",\n'
      '                  rec("MA1 보행속도", "⑤ 532 제외", [r for r in walk if r["uid"] != "532"], "군당 n 미보고")))\n',
      '    # 2026-09-18: 532 의 군당 n 은 원문에 보고돼 있음(균등분할 기재 오류 정정) → ⑤ 축은 MA2 665(SD 미보고→p 역산)만 남는다\n')
patch(os.path.join(BASE, "build_ma_sensitivity_table.py"),
      '    out.append(row("Excluding imputed input", sens("MA1", "⑤ 532 제외"), False))\n',
      '    # 2026-09-18: MA1 에는 복원 입력이 없다(532 군당 n 원문 보고 확인) — 행 삭제\n')

# ── ②③ Table 2 분석 표본 ─────────────────────────────────────────
b = os.path.join(BASE, "build_ma_char_table.py")
patch(b, '"461": "57", "532": "102", "617": "54",', '"461": "57", "532": "101", "617": "54",')
patch(b, '"931": "73", "1069": "146", "14": "150", "CT0025": "80",', '"931": "73", "1069": "146", "14": "250", "CT0025": "80",')
patch(b, "#   walking: n_pos+n_neg (532 는 Exp1+Exp2 논문 내 합성 = 58+44)\n#   14 Moser: 열쇠 도움행동 Ro vs R+ 대비 = 6조건 450시행 중 2조건 × 75 = 150",
      "#   walking: n_pos+n_neg (532 는 Exp1+Exp2 논문 내 합성 = (27+31)+(19+24) = 101 — 2026-09-18 원문 인원으로 정정)\n"
      "#   14 Moser: 열쇠 도움행동 Ro vs R+ 대비 = Ro(O−·O+ 50+50) 100 + R+(50+100) 150 = 250 (Table 4 셀 합; 2026-09-18 정정)")

# ── deviation_log D3-3 ──────────────────────────────────────────
patch(os.path.join(FT, "deviation_log.md"),
      "| 532 | 군당 n 미보고 → 총 N 균등분할 가정 | 3군 설계 명시 | ⑤에서 제외 후 재계산 |",
      "| 532 | ~~군당 n 미보고 → 총 N 균등분할 가정~~ **정정(2026-09-18)**: 원문 §Participants 에 조건별 인원 명시(27/31/29 · 19/24/22) — 8월 기재 오류. 입력을 원문 값으로 교체, ⑤ 축에서 제외 | 원문 확인 | 재계산: Exp1 g −0.359·Exp2 g −0.880, MA1 합성 −0.47 불변 |")
print("OK — 입력·정의 정정 완료. 파이프라인 재실행 필요")
