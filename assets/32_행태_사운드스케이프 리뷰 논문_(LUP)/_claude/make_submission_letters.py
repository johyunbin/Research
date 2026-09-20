# -*- coding: utf-8 -*-
"""
Paper32 — 투고용 하이라이트·커버레터 (2026-09-20)
서식은 사용자가 투고 폴더에 넣어 둔 예시 파일(이전 투고본)을 그대로 쓴다: 문단 수·순서가 같도록 글만 바꿔 넣는다.
  01_Highlights.docx  : 'Highlights' + 글머리 5개(각 85자 이하, 공백 포함 — Elsevier 규정)
  00_Cover_Letter.docx: 제목 · 날짜 · 편집인 · 본문 · 서명
예시 원본은 _claude/submission/format_examples/ 에 보관한다(처음 실행할 때 복사).
"""
import os, sys, shutil
from docx import Document

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
SUB = os.path.join(BASE, "..", "01_논문작업", sys.argv[1] if len(sys.argv) > 1 else "260921_LUP_투고")
EX = os.path.join(BASE, "submission", "format_examples")
os.makedirs(EX, exist_ok=True)
TITLE = ("Soundscape and observable behaviour in urban open space: a systematic review and meta-analysis "
         "of evidence in both directions")

HIGHLIGHTS = [
    # 2026-09-20 재작성: 예시 LUP 리뷰 4편의 하이라이트 21개는 모두 주어로 시작하는 평서문 한 문장이고 마침표로 끝난다(세미콜론·앞세운 한정구 없음)
    "113 studies on sound and observable behaviour were synthesised in both directions.",
    "Most findings from sound to behaviour (76%) ran in the hypothesised direction.",
    "Only social interaction showed a pooled difference between acoustic conditions.",
    "42% of the evidence ran from activity to the acoustic environment or soundscape.",
    "Four of ten planning actions had moderate support, and none met a design standard.",
]

LETTER = [
    "Cover Letter",
    "September 20, 2026",          # 사용자가 제출일에 맞춰 고침(2026-09-20)
    "Prof. Christian Albert",
    "Prof. Iryna Dronova",
    "Prof. Weiqi Zhou",
    "Co-Editors-in-Chief",
    "Landscape and Urban Planning",
    "Dear Editors:",
    # 예시의 런 서식을 그대로 쓴다: 앞말 · 제목(굵게) · 뒷말 · 학술지명(기울임) · 마침표
    ["I am pleased to submit my manuscript entitled “", TITLE, "” for consideration as a Review Article in ", "Landscape and Urban Planning", "."],
    "Sound shapes how public space is used, yet planning has dealt with it mainly through noise limits set to protect health. "
    "Soundscape research has reframed sound as an acoustic environment perceived in context, but its outcomes have remained largely perceptual. "
    "What people are observed to do in such places, whether they walk faster, stay longer or interact more, has not been synthesised across behavioural domains, "
    "and the sound that activity and occupancy themselves generate has usually been left out. "
    "The closest earlier reviews dealt with physical activity alone, with the association between landscape elements and soundscape perception, "
    "or with the health benefits of natural sound.",
    "This review covers both directions. Following a preregistered protocol and the PRISMA 2020 statement, it synthesises 113 studies of urban and landscape public space "
    "in which the acoustic environment is either the exposure or the outcome, combining a tally of the direction of effect, four random-effects meta-analyses and a rating of the evidence behind ten planning actions. "
    "Among the clusters contrasting acoustic conditions, only social interaction gave a pooled effect "
    "distinguishable from zero (g = +0.68), and that estimate depended on individual studies. "
    "None of the ten planning actions was strong enough to serve as a design standard, and four were moderately supported. "
    "Of the included studies, 71% appeared from 2020 onwards, as sensing-based measurement was added to surveys and observation, "
    "so a synthesis of this kind has only recently become possible.",
    "I believe the work is well suited to Landscape and Urban Planning. The journal has published soundscape research that planners draw on, including the descriptor framework of Aletta, Kang and Axelsson (2016), "
    "a meta-analysis of landscape elements and soundscape perception (Zhang, Ma, et al., 2025) and a field experiment on natural sound and social interaction in urban parks (Chen & Kang, 2023). "
    "This review adds the behavioural evidence that those syntheses leave out. It reports pooled estimates separately from the planning actions derived from them, "
    "so that readers can see which actions are defensible now, such as controlling mechanical and maintenance noise where social interaction is intended, "
    "and which should be treated as hypotheses to be monitored. It also identifies where field experiments are most needed. "
    "Extracted data, analysis code and the record of protocol deviations will be made public on acceptance.",
    "This manuscript is original, has not been published previously, and is not under consideration elsewhere. I am the sole author and declare no competing interests.",
    "Thank you for considering this work. I look forward to your response.",
    "Sincerely,",
    "Hyun In Jo",
    "",
    "Corresponding author",
    "Department of Architectural Engineering,",
    "Hanyang University, Seoul 04763, Republic of Korea",
    "Email: best2012@hanyang.ac.kr",
]


def fill(path, texts, bullet=""):
    src = os.path.join(EX, os.path.basename(path))
    if not os.path.exists(src):
        shutil.copy2(path, src)                       # 예시 원본 보관(이후 실행은 이 사본을 서식으로 쓴다)
    d = Document(src)
    ps = d.paragraphs
    assert len(ps) == len(texts), f"{os.path.basename(path)}: 예시 문단 {len(ps)}개 ↔ 새 글 {len(texts)}개"
    for p, t in zip(ps, texts):
        runs = p.runs
        if not runs:
            assert not t, f"예시의 빈 문단 자리에 글이 있다: {t[:30]}"
            continue
        if isinstance(t, list):                       # 런 단위로 바꿔 넣는다(굵게·기울임 유지)
            assert len(runs) == len(t), f"예시 문단의 런 {len(runs)}개 ↔ 새 글 {len(t)}개"
            for r, x in zip(runs, t):
                r.text = x
            continue
        runs[0].text = t
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    d.save(path)
    print(f"[저장] {os.path.basename(path)} · 문단 {len(texts)}개")


for h in HIGHLIGHTS:
    assert len(h) <= 85, (len(h), h)
fill(os.path.join(SUB, "01_Highlights.docx"), ["Highlights"] + ["• " + h for h in HIGHLIGHTS] + [""])
fill(os.path.join(SUB, "00_Cover_Letter.docx"), LETTER)
print("하이라이트 글자 수:", [len(h) for h in HIGHLIGHTS])
print("커버레터 본문 단어 수:", sum(len((" ".join(x) if isinstance(x, list) else x).split()) for x in LETTER[8:14]))
for x in [(" ".join(y) if isinstance(y, list) else y) for y in LETTER] + HIGHLIGHTS:
    assert "—" not in x and " – " not in x
