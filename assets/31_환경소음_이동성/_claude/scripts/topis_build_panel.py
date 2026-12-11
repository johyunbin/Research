# -*- coding: utf-8 -*-
# TOPIS 월별 교통량(2020-2023, 상시 조사지점) → 지점-일 교통량 패널 + 지점-행정동 매칭 + 동 체류 dose.
# 주간 = 06~21시(16시간), 야간 = 22~05시 — S-DoT 소음 패널(build_daily_panel.py)과 같은 창.
# 품질관리: 해당 창의 시간값이 하나라도 결측/비수치면 제외, 0 교통량 제외,
#           지점별 같은 요일유형(평일/주말·공휴일) 중앙값 대비 0.3배 미만·3배 초과(검지기 이상) 제외.
import os, re, glob, json
import numpy as np
import pandas as pd

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
P = os.path.join(ROOT, "data", "processed")
RAW = r"T:\00_BACKUP\01_한양대학교\00_연구실\00_프로젝트\★_논문화 프로젝트\27_환경소음_이동성(TRD, 제1☆27, 27)\_claude\data_raw\topis"
GEO = os.path.join(ROOT, "data", "reference", "admdong_seoul_ver20220101.geojson")
BASE0, BASE1 = "2022-07-01", "2023-12-31"
XWALK = {"11305590": "11305595", "11305600": "11305603", "11305606": "11305608",
         "11305610": "11305615", "11305620": "11305625", "11305630": "11305635",
         "11740525": "11740520", "11740526": "11740520"}
DAYH = [f"{h}시" for h in range(6, 22)]
NIGHTH = [f"{h}시" for h in (22, 23, 0, 1, 2, 3, 4, 5)]

# ---------- 1. 원자료 읽기 ----------
frames, coords = [], {}
files = sorted(glob.glob(os.path.join(RAW, "topis_volume_*.xlsx")))
assert len(files) == 48, len(files)
for f in files:
    x = pd.ExcelFile(f)
    dsh = [s for s in x.sheet_names if re.match(r"^\d{4}년 ?\d{2}월$", s.strip())]
    assert len(dsh) == 1, (f, x.sheet_names)
    d = pd.read_excel(f, sheet_name=dsh[0], dtype={"일자": str, "지점번호": str})
    d.columns = [str(c).strip() for c in d.columns]
    miss = [c for c in ["일자", "지점번호", "방향"] + DAYH + NIGHTH if c not in d.columns]
    assert not miss, (f, miss)
    d = d[["일자", "지점번호", "방향"] + DAYH + NIGHTH]
    frames.append(d)
    csh = [s for s in x.sheet_names if "좌표" in s]
    if csh:
        c = pd.read_excel(f, sheet_name=csh[0], dtype={"지점번호": str})
        c.columns = [str(k).strip() for k in c.columns]
        for _, r in c.iterrows():
            try:
                coords[str(r["지점번호"]).strip()] = (float(r["위도"]), float(r["경도"]), str(r["지점명칭"]).strip())
            except (ValueError, KeyError, TypeError):
                pass
raw = pd.concat(frames, ignore_index=True)
raw["지점번호"] = raw["지점번호"].astype(str).str.strip()
raw["date"] = pd.to_datetime(raw["일자"].astype(str).str.slice(0, 8), format="%Y%m%d", errors="coerce")
raw = raw.dropna(subset=["date"])
for c in DAYH + NIGHTH:
    raw[c] = pd.to_numeric(raw[c], errors="coerce")
print(f"원자료 행 {len(raw):,} · 지점 {raw['지점번호'].nunique()} · 기간 {raw['date'].min().date()}~{raw['date'].max().date()}")

# ---------- 2. 지점-일 집계 ----------
g = raw.groupby(["지점번호", "date"])
day = g[DAYH].sum(min_count=1).sum(axis=1, min_count=1)
day_ok = g[DAYH].apply(lambda b: bool(b.notna().all().all()))
night = g[NIGHTH].sum(min_count=1).sum(axis=1, min_count=1)
night_ok = g[NIGHTH].apply(lambda b: bool(b.notna().all().all()))
ndir = g.size()
sd = pd.DataFrame({"vol_day": day, "day_ok": day_ok, "vol_night": night, "night_ok": night_ok,
                   "n_rows": ndir}).reset_index().rename(columns={"지점번호": "station"})
n_all = len(sd)
sd.loc[~sd["day_ok"] | (sd["vol_day"] <= 0), "vol_day"] = np.nan
sd.loc[~sd["night_ok"] | (sd["vol_night"] <= 0), "vol_night"] = np.nan
# 요일유형별 지점 중앙값 대비 이상치(검지기 고장) 제외
HOL = set(pd.read_csv(os.path.join(P, "analysis_panel.csv"), usecols=["date", "holiday"])
          .drop_duplicates().query("holiday == 1")["date"])
sd["offday"] = (sd["date"].dt.dayofweek >= 5) | sd["date"].dt.strftime("%Y-%m-%d").isin(HOL)
for col in ("vol_day", "vol_night"):
    med = sd.groupby(["station", "offday"])[col].transform("median")
    r = sd[col] / med
    bad = (r < 0.3) | (r > 3.0)
    print(f"  {col}: 결측/0 {sd[col].isna().sum():,} · 이상치 제외 {int(bad.sum()):,} / {n_all:,}")
    sd.loc[bad, col] = np.nan

# ---------- 3. 지점 좌표 → 행정동 ----------
def ring_contains(x, y, ring):
    inside = False; n = len(ring); j = n - 1
    for i in range(n):
        xi, yi = ring[i][0], ring[i][1]; xj, yj = ring[j][0], ring[j][1]
        if ((yi > y) != (yj > y)) and (x < (xj - xi) * (y - yi) / (yj - yi + 1e-18) + xi):
            inside = not inside
        j = i
    return inside

gj = json.load(open(GEO, encoding="utf-8"))
polys = []
for ft in gj["features"]:
    pr = ft["properties"]; gm = ft["geometry"]
    code = str(pr.get("adm_cd2", ""))[:8]
    parts = gm["coordinates"] if gm["type"] == "MultiPolygon" else [gm["coordinates"]]
    xs = [p[0] for part in parts for p in part[0]]; ys = [p[1] for part in parts for p in part[0]]
    polys.append((code, pr.get("adm_nm", ""), parts, float(np.mean(xs)), float(np.mean(ys))))

meta = []
for st in sorted(sd["station"].unique()):
    if st not in coords:
        meta.append((st, np.nan, np.nan, "", "", "")); continue
    lat, lon, nm = coords[st]
    hit = [(c, a) for c, a, parts, _, _ in polys
           if any(ring_contains(lon, lat, part[0]) and not any(ring_contains(lon, lat, h) for h in part[1:])
                  for part in parts)]
    code, adm = hit[0] if hit else ("", "")
    meta.append((st, lat, lon, nm, code, adm))
meta = pd.DataFrame(meta, columns=["station", "lat", "lon", "name", "adm_cd", "adm_nm"])
meta["dose_key"] = meta["adm_cd"].map(lambda c: XWALK.get(c, c))
print(f"지점 {len(meta)} · 좌표 있음 {meta['lat'].notna().sum()} · 서울 행정동 매칭 {(meta['adm_cd'] != '').sum()}")
cent = pd.DataFrame([(c, cx, cy) for c, _, _, cx, cy in polys], columns=["adm_cd", "cx", "cy"])
cent["dose_key"] = cent["adm_cd"].map(lambda c: XWALK.get(c, c))

# ---------- 4. 동 체류 dose (분석 패널과 같은 정의) ----------
lp = pd.read_csv(os.path.join(P, "livingpop_dong_daily_2020-2023.csv"), dtype={"adm_cd": str})
lp["date"] = pd.to_datetime(lp["date"]); lp["dose_key"] = lp["adm_cd"].map(lambda c: XWALK.get(c, c))
lpa = lp.groupby(["dose_key", "date"], as_index=False)[["lp_day", "lp_night"]].sum()
base = lpa[(lpa["date"] >= BASE0) & (lpa["date"] <= BASE1)].groupby("dose_key")[["lp_day", "lp_night"]].mean()
lpa = lpa.merge(base.add_prefix("base_"), left_on="dose_key", right_index=True, how="left")
lpa["lp_day_logrel"] = np.log(lpa["lp_day"] / lpa["base_lp_day"])
lpa["lp_night_logrel"] = np.log(lpa["lp_night"] / lpa["base_lp_night"])

# 반경 1 km 내 동(중심점 기준) 평균 dose — 민감도용
def hav(lat1, lon1, lat2, lon2):
    R = 6371.0; p = np.pi / 180
    a = np.sin((lat2 - lat1) * p / 2) ** 2 + np.cos(lat1 * p) * np.cos(lat2 * p) * np.sin((lon2 - lon1) * p / 2) ** 2
    return 2 * R * np.arcsin(np.sqrt(a))
nb = []
for _, m in meta.dropna(subset=["lat"]).iterrows():
    dk = cent.loc[hav(m["lat"], m["lon"], cent["cy"].values, cent["cx"].values) <= 1.0, "dose_key"].unique().tolist()
    if m["dose_key"] and m["dose_key"] not in dk:
        dk.append(m["dose_key"])
    nb += [(m["station"], k) for k in dk]
nb = pd.DataFrame(nb, columns=["station", "dose_key"])
lp1k = (nb.merge(lpa[["dose_key", "date", "lp_day_logrel"]], on="dose_key")
          .groupby(["station", "date"], as_index=False)["lp_day_logrel"].mean()
          .rename(columns={"lp_day_logrel": "lp_day_logrel_1km"}))

out = (sd.merge(meta[["station", "lat", "lon", "name", "adm_cd", "dose_key"]], on="station", how="left")
         .merge(lpa[["dose_key", "date", "lp_day_logrel", "lp_night_logrel"]], on=["dose_key", "date"], how="left")
         .merge(lp1k, on=["station", "date"], how="left"))
out = out.drop(columns=["day_ok", "night_ok"])
dst = os.path.join(P, "topis_station_daily_2020-2023.csv")
out.to_csv(dst, index=False, encoding="utf-8-sig")
meta.to_csv(os.path.join(P, "topis_station_meta.csv"), index=False, encoding="utf-8-sig")
w = out[(out["date"] >= "2020-04-01")]
print(f"저장 {dst}: 지점-일 {len(out):,} · 분석창 유효 주간 {w['vol_day'].notna().sum():,} · 지점 {w['station'].nunique()} · "
      f"dose 결합 {w['lp_day_logrel'].notna().sum():,}")
