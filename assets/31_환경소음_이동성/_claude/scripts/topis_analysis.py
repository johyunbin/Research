# -*- coding: utf-8 -*-
# TOPIS 교통량 연계 분석 (2026-09-22). 기존 설계와 같은 이원 고정효과(반복 demeaning) + 군집 SE.
#  T1 체류→교통: ln(주간 교통량_kt) ~ 지점 FE + 날짜 FE + 소재 동 주간 dose (동 군집)
#  T2 교통→소음: S-DoT Lday_st ~ 센서 FE + 날짜 FE + ln(최근접 조사지점 주간 교통량) (지점 군집), ≤500 m / ≤200 m
#  T2b 같은 표본에서 dose 단독 / dose+교통량 동시 투입
#  T3 도시 전체 교통량 지수(같은 달 기준기간 대비) — 거리두기 단계 구간별 평균, 에너지 합산 dB 환산(참고치)
import os, json
import numpy as np
import pandas as pd
import statsmodels.api as sm

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
P = os.path.join(ROOT, "data", "processed")
CACHE = os.path.join(ROOT, "_claude", "figures_trd", "cache"); os.makedirs(CACHE, exist_ok=True)
A0, A1 = "2020-04-01", "2023-12-31"
BASE0, BASE1 = "2022-07-01", "2023-12-31"
OUTJ = os.path.join(P, "topis_results.json")
res = {}


def twfe(df, y, xs, g1, g2, cl, iters=200, tol=1e-10):
    d = df.dropna(subset=[y] + xs + [g1, g2, cl]).reset_index(drop=True)
    f1 = pd.factorize(d[g1])[0]; f2 = pd.factorize(d[g2])[0]
    n1, n2 = f1.max() + 1, f2.max() + 1; c1, c2 = np.bincount(f1), np.bincount(f2)

    def dm(v):
        v = v.astype(float).copy()
        for _ in range(iters):
            a = (np.bincount(f1, v, n1) / c1)[f1]; v -= a
            b = (np.bincount(f2, v, n2) / c2)[f2]; v -= b
            if max(np.abs(a).max(), np.abs(b).max()) < tol:
                break
        return v
    Y = dm(d[y].values); X = np.column_stack([dm(d[c].values) for c in xs])
    r = sm.OLS(Y, X).fit(cov_type="cluster", cov_kwds={"groups": pd.factorize(d[cl])[0]})
    out = {"n": int(len(d)), "n_g1": int(n1), "n_dates": int(n2), "n_clusters": int(d[cl].nunique())}
    for i, c in enumerate(xs):
        lo, hi = r.conf_int()[i]
        out[c] = {"b": float(r.params[i]), "se": float(r.bse[i]), "p": float(r.pvalues[i]),
                  "lo": float(lo), "hi": float(hi)}
    return out, d, Y, X


def show(tag, o, x):
    e = o[x]
    print(f"  {tag}: {x} b={e['b']:+.3f} (SE {e['se']:.3f}, 95% CI {e['lo']:+.2f} to {e['hi']:+.2f}, p={e['p']:.3g}) "
          f"N={o['n']:,} units={o['n_g1']} clusters={o['n_clusters']}")


def binned(Y, X, k=10):
    q = pd.qcut(X, k, labels=False, duplicates="drop")
    g = pd.DataFrame({"x": X, "y": Y, "q": q}).groupby("q")
    return pd.DataFrame({"x": g["x"].mean(), "y": g["y"].mean(), "se": g["y"].std() / np.sqrt(g["y"].count())})


# ---------------- 자료 ----------------
st = pd.read_csv(os.path.join(P, "topis_station_daily_2020-2023.csv"), parse_dates=["date"],
                 dtype={"station": str, "adm_cd": str, "dose_key": str})
st["lnV"] = np.log(st["vol_day"])
sw = st[(st["date"] >= A0) & (st["date"] <= A1)].copy()
res["stations_total"] = int(st["station"].nunique())
res["stations_seoul_dong"] = int(st.dropna(subset=["dose_key"])["station"].nunique())

# ---------------- T1 체류 → 교통 ----------------
print("[T1] presence -> traffic")
o1, d1, Y1, X1 = twfe(sw, "lnV", ["lp_day_logrel"], "station", "date", "dose_key")
show("T1 host dong", o1, "lp_day_logrel"); res["T1"] = o1
o1b, _, _, _ = twfe(sw, "lnV", ["lp_day_logrel_1km"], "station", "date", "station")
show("T1 1-km", o1b, "lp_day_logrel_1km"); res["T1_1km"] = o1b
binned(Y1, X1[:, 0]).to_csv(os.path.join(CACHE, "topis_T1_binned.csv"))

# ---------------- T2 교통 → 소음 ----------------
print("[T2] traffic -> noise")
meta = pd.read_csv(os.path.join(P, "topis_station_meta.csv"), dtype={"station": str}).dropna(subset=["lat"])
sm_ = pd.read_csv(os.path.join(P, "sensor_dong_map.csv"), dtype={"serial": str})
sm_ = sm_[sm_["matched"] == 1][["serial", "lat", "lon"]]
R = 6371000.0; rad = np.pi / 180
la1 = sm_["lat"].values[:, None] * rad; lo1 = sm_["lon"].values[:, None] * rad
la2 = meta["lat"].values[None, :] * rad; lo2 = meta["lon"].values[None, :] * rad
a = np.sin((la2 - la1) / 2) ** 2 + np.cos(la1) * np.cos(la2) * np.sin((lo2 - lo1) / 2) ** 2
D = 2 * R * np.arcsin(np.sqrt(a))
j = D.argmin(axis=1)
pairs = pd.DataFrame({"serial": sm_["serial"].values, "station": meta["station"].values[j], "dist_m": D.min(axis=1)})
pan = pd.read_csv(os.path.join(P, "analysis_panel.csv"), usecols=["serial", "date", "dose_key", "Leq_day", "lp_day_logrel"],
                  dtype={"serial": str, "dose_key": str}, parse_dates=["date"])
res["T2"] = {}
for cut in (500, 200):
    pr = pairs[pairs["dist_m"] <= cut]
    m = pan.merge(pr, on="serial").merge(sw[["station", "date", "lnV"]], on=["station", "date"], how="inner")
    o2, d2, Y2, X2 = twfe(m, "Leq_day", ["lnV"], "serial", "date", "station")
    show(f"T2 <= {cut} m", o2, "lnV")
    o2["n_sensors"] = int(d2["serial"].nunique()); o2["n_stations"] = int(d2["station"].nunique())
    o2["median_dist_m"] = float(pr[pr["serial"].isin(d2["serial"])]["dist_m"].median())
    res["T2"][str(cut)] = o2
    binned(Y2, X2[:, 0]).to_csv(os.path.join(CACHE, f"topis_T2_binned_{cut}m.csv"))
    if cut == 500:
        # T2b: 같은 표본에서 dose 단독 vs dose+교통량
        m_same = m.dropna(subset=["lnV", "lp_day_logrel", "Leq_day"])   # 두 모형 동일 표본
        ob, _, _, _ = twfe(m_same, "Leq_day", ["lp_day_logrel"], "serial", "date", "dose_key")
        oc, _, _, _ = twfe(m_same, "Leq_day", ["lp_day_logrel", "lnV"], "serial", "date", "dose_key")
        show("T2b dose only", ob, "lp_day_logrel"); show("T2b dose+lnV", oc, "lp_day_logrel"); show("T2b dose+lnV", oc, "lnV")
        res["T2b_dose_only"] = ob; res["T2b_dose_lnV"] = oc

# ---------------- T3 도시 전체 교통량 지수 ----------------
print("[T3] citywide traffic index")
cov = sw.groupby("station")["vol_day"].apply(lambda s: s.notna().mean())
good = cov[cov >= 0.8].index
t = st[st["station"].isin(good)].copy()
t["m"] = t["date"].dt.month
bm = t[(t["date"] >= BASE0) & (t["date"] <= BASE1)].groupby(["station", "m"])["vol_day"].mean().rename("base_m")
t = t.join(bm, on=["station", "m"])
t["ratio"] = t["vol_day"] / t["base_m"]
idx = t[(t["date"] >= A0) & (t["date"] <= A1)].groupby("date")["ratio"].mean().rename("traffic_index")
# 같은 방식의 도시 전체 주간 체류 인구 지수
lp = pd.read_csv(os.path.join(P, "livingpop_dong_daily_2020-2023.csv"), parse_dates=["date"])
tot = lp.groupby("date")["lp_day"].sum().rename("lp").to_frame()
tot["m"] = tot.index.month
bl = tot[(tot.index >= BASE0) & (tot.index <= BASE1)].groupby("m")["lp"].mean()
tot["presence_index"] = tot["lp"] / tot["m"].map(bl)
ix = pd.concat([idx, tot["presence_index"]], axis=1, sort=True).loc[A0:A1]
ix.to_csv(os.path.join(CACHE, "topis_T3_index.csv"))
dist = pd.read_csv(os.path.join(P, "distancing_daily_2020-2023.csv"), parse_dates=["date"]).set_index("date")
strong = dist["stringency"] >= 4
PH = {"a": ("2020-12-08", "2021-02-14"), "b": ("2021-07-12", "2021-09-30"),
      "c": ("2021-11-01", "2021-12-05"), "d": ("2022-03-01", "2022-04-17")}
res["T3"] = {"n_stations": int(len(good))}
for k, (s0, s1) in PH.items():
    w = ix.loc[s0:s1]
    res["T3"][k] = {"traffic": float(w["traffic_index"].mean()), "presence": float(w["presence_index"].mean())}
sidx = ix.join(strong.rename("strong")).dropna(subset=["strong"])
for lab, msk in (("strong", sidx["strong"]), ("restriction_era_other", (~sidx["strong"]) & (sidx.index < "2022-04-18"))):
    w = sidx[msk]
    res["T3"][lab] = {"traffic": float(w["traffic_index"].mean()), "presence": float(w["presence_index"].mean()),
                      "days": int(len(w))}
for k, v in res["T3"].items():
    if isinstance(v, dict) and "traffic" in v:
        v["traffic_dB"] = float(10 * np.log10(v["traffic"]))
        print(f"  {k}: traffic {v['traffic']:.3f} ({v['traffic_dB']:+.2f} dB) · presence {v['presence']:.3f}")
json.dump(res, open(OUTJ, "w", encoding="utf-8"), indent=1)
print("→", OUTJ)
