# -*- coding: utf-8 -*-
"""
Paper32 — 10% 재스크리닝 시트에 국문 번역 열 추가 (2026-09-18 사용자 요청: 영문 초록은 읽는 데 오래 걸림)

입력: screening/rescreen10/rescreen10_sheet_20260917_231825.xlsx (원 시트 · Instructions + Rescreen)
      <scratch>/rescreen_ko/ko_1..4.json  (서브에이전트 완역: [{"id","title_ko","abstract_ko"}])
출력: screening/rescreen10/rescreen10_sheet_KO_<타임코드>.xlsx
  - Rescreen 열: Seq · Record ID · Year · Journal · Title · 제목(국문) · Abstract · 초록(국문) · DOI · Decision · Exclusion code · Note
  - Decision / Exclusion code 드롭다운 유지 · 원 시트에 이미 적힌 판정은 그대로 옮긴다
  - rescreen10_agreement.py 는 열 이름(Record ID·Title·Decision·Exclusion code)으로 읽으므로 그대로 채점된다
※ 원 판정(참값)은 이 스크립트가 읽지 않는다 — 블라인드 유지.
"""
import os, sys, json, glob, datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE, "screening", "rescreen10", "rescreen10_sheet_20260917_231825.xlsx")
KO_DIR = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
    os.environ.get("TEMP", ""), "claude", "C--Users-wh850-Research",
    "d5046229-b7cb-4599-9405-2e2cad66681d", "scratchpad", "rescreen_ko")

ko = {}
for p in sorted(glob.glob(os.path.join(KO_DIR, "ko_*.json"))):
    for r in json.load(open(p, encoding="utf-8")):
        ko[int(r["id"])] = (r.get("title_ko", "").strip(), r.get("abstract_ko", "").strip())
print(f"[번역] {len(ko)}건 로드 ({KO_DIR})")

wb0 = load_workbook(SRC)
ws0 = wb0["Rescreen"]
head = [c.value for c in ws0[1]]
ci = {n: head.index(n) for n in head}
rows = [r for r in ws0.iter_rows(min_row=2, values_only=True) if r[ci["Record ID"]] is not None]
missing = [r[ci["Record ID"]] for r in rows if int(r[ci["Record ID"]]) not in ko]
if missing:
    raise SystemExit(f"⚠️ 번역 누락 {len(missing)}건: {missing[:10]}")
empty = [r[ci["Record ID"]] for r in rows if (r[ci["Abstract"]] or "").strip() and not ko[int(r[ci["Record ID"]])][1]]
if empty:
    raise SystemExit(f"⚠️ 초록 번역이 빈 레코드 {len(empty)}건: {empty[:10]}")

wb = Workbook()
ins = wb.active; ins.title = "Instructions"
for r in wb0["Instructions"].iter_rows(values_only=True):
    ins.append(list(r))
ins.append([""])
ins.append(["※ '제목(국문)'·'초록(국문)' 열은 읽기 보조용 완역입니다. 판정 근거는 영문 원문(Title·Abstract)이며, 번역이 모호하면 원문을 확인하세요."])
ins.column_dimensions["A"].width = 130
for row in ins.iter_rows():
    for c in row:
        c.alignment = Alignment(wrap_text=True, vertical="top")

ws = wb.create_sheet("Rescreen")
H = ["Seq", "Record ID", "Year", "Journal", "Title", "제목(국문)", "Abstract", "초록(국문)", "DOI", "Decision", "Exclusion code", "Note"]
ws.append(H)
for c in ws[1]:
    c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7"); c.alignment = Alignment(wrap_text=True, vertical="top")
carried = 0
for r in rows:
    rid = int(r[ci["Record ID"]]); tko, ako = ko[rid]
    dec, code, note = r[ci["Decision"]], r[ci["Exclusion code"]], r[ci["Note"]]
    carried += bool(dec)
    ws.append([r[ci["Seq"]], rid, r[ci["Year"]], r[ci["Journal"]], r[ci["Title"]], tko, r[ci["Abstract"]], ako, r[ci["DOI"]], dec, code, note])
widths = [5, 9, 6, 22, 34, 34, 60, 70, 24, 12, 12, 24]
for i, w in enumerate(widths, 1):
    ws.column_dimensions[ws.cell(1, i).column_letter].width = w
for row in ws.iter_rows(min_row=2):
    for c in row:
        c.alignment = Alignment(wrap_text=True, vertical="top")
    row[7].font = Font(size=11)          # 초록(국문)
n = ws.max_row
dv1 = DataValidation(type="list", formula1='"Include,Uncertain,Exclude"', allow_blank=True); ws.add_data_validation(dv1); dv1.add(f"J2:J{n}")
dv2 = DataValidation(type="list", formula1='"EX1,EX2,EX3,EX4,EX5,EX6,EX7"', allow_blank=True); ws.add_data_validation(dv2); dv2.add(f"K2:K{n}")
ws.freeze_panes = "C2"
ws.auto_filter.ref = ws.dimensions
# 영문 원문 열은 접어 둔다(필요하면 펼쳐 보게) — 판정 근거는 원문이므로 숨기지 않고 접기만
ws.column_dimensions.group("E", "E", hidden=False)
ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
out = os.path.join(BASE, "screening", "rescreen10", f"rescreen10_sheet_KO_{ts}.xlsx")
wb.save(out)
print(f"[저장] {out} · {n - 1}행 · 기존 판정 이월 {carried}건")
