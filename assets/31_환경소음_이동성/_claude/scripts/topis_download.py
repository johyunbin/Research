# -*- coding: utf-8 -*-
# TOPIS 「서울특별시 교통량 조사자료」 월별 xlsx(2020-01~2023-12) 다운로드 (2026-09-22, 사용자 승인).
# 공개 자료실(로그인 불필요). 원자료는 동기화되지 않는 T7 드라이브에 읽기 전용으로 보관한다.
# 사용: python topis_download.py [--first]   (--first: 첫 파일만 받아 구조 확인)
import os, sys, json, time
import urllib.request, urllib.parse, http.cookiejar

BASE = "https://topis.seoul.go.kr"
OUT = r"T:\00_BACKUP\01_한양대학교\00_연구실\00_프로젝트\★_논문화 프로젝트\27_환경소음_이동성(TRD, 제1☆27, 27)\_claude\data_raw\topis"
os.makedirs(OUT, exist_ok=True)
_op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()))
_H = {"User-Agent": "Mozilla/5.0", "Referer": BASE + "/refRoom/openRefRoom_2.do"}


def post(path, data, timeout=120):
    req = urllib.request.Request(BASE + path, data=urllib.parse.urlencode(data).encode("utf-8"), headers=_H)
    with _op.open(req, timeout=timeout) as r:
        return r.read(), r.headers.get("content-type")


_op.open(urllib.request.Request(BASE + "/refRoom/openRefRoom_2.do", headers=_H), timeout=60).read()

rows = []
for y in ("2020", "2021", "2022", "2023"):
    body, _ = post("/refroom/selectRefRoomListASC.do", {"blbdDivCd": "08", "bdwrDivCd": y, "mainBdwrRowNum": 12})
    for x in json.loads(body.decode("utf-8"))["rows"]:
        rows.append((y, x["bdwrTtlNm"], x["apndFileNm"], x["apndFilePathNm"], str(x["bdwrSeq"])))
assert len(rows) == 48, len(rows)
json.dump(rows, open(os.path.join(OUT, "_filelist.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

todo = rows[:1] if "--first" in sys.argv else rows
for y, ttl, fn, path, seq in todo:
    mm = ttl.split("월")[0].zfill(2)
    dst = os.path.join(OUT, f"topis_volume_{y}-{mm}.xlsx")
    if os.path.exists(dst) and os.path.getsize(dst) > 10000:
        print("skip", dst); continue
    content, ctype = post("/downloadFileRefRoom.do",
                          {"apndFileNm": fn, "apndFilePathNm": path, "bdwrSeq": seq, "blbdDivCd": "08"}, timeout=300)
    assert content[:2] == b"PK", f"xlsx 아님: {y}-{mm} {ctype} {content[:200]!r}"
    open(dst, "wb").write(content)
    print(f"{y}-{mm}  {len(content)/1e6:.1f} MB  ← {fn}")
    time.sleep(1.0)
