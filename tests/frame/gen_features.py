"""Makes ../cases/features.in, the standard input of ../cases/features.bas: made-up sales and
what pandas makes of them (windows, ranks, bins, pivots, dates, texts, joins).

    python gen_features.py

Needs pandas, numpy and scipy (for the rank correlation).
"""

import os
import re

import numpy as np
import pandas as pd

here = os.path.dirname(os.path.abspath(__file__))
files = []


def save(df, name):
    files.append((name, df.to_csv(index=False, float_format="%.17g", lineterminator="\n")))


rng = np.random.default_rng(20)
n = 80
cities = np.array(["Bangkok", "Chiang Mai", "Phuket", "เชียงใหม่"])
s = pd.DataFrame(
    {
        "id": np.arange(1, n + 1),
        "day": pd.Timestamp("2023-11-20") + pd.to_timedelta(np.sort(rng.integers(0, 420, n)), unit="D"),
        "city": cities[rng.integers(0, 4, n)],
        "kind": np.array(["tea", "coffee", "cake"])[rng.integers(0, 3, n)],
        "price": np.round(rng.gamma(3, 40, n), 2),
        "qty": rng.integers(1, 9, n).astype(float),
        "stars": rng.integers(1, 6, n).astype(float),
        "code": [f"{a}-{b:03d}/{c}" for a, b, c in zip(rng.choice(["ab", "Cd", "ef gh"], n), rng.integers(0, 500, n), rng.choice(["x", "yy"], n))],
    }
)
s.loc[[0, 9, 10, 11, 30, 55, 79], "price"] = np.nan
s.loc[[4, 20, 21], "qty"] = np.nan
s.loc[[7, 33], "city"] = np.nan
s.loc[[12], "code"] = np.nan
flat = s.copy()
flat["day"] = flat.day.dt.strftime("%Y-%m-%d")
save(flat, "sales.csv")
base = flat[["id", "city", "price", "qty"]]

# windows
w = base.copy()
p = w.price
for f in ("mean", "sum", "std", "var", "min", "max", "median", "count"):
    w["r_" + f] = getattr(p.rolling(5, min_periods=2), f)()
w["r_p90"] = p.rolling(7, min_periods=1).quantile(0.9)
w["r_mid"] = p.rolling(4, min_periods=1, center=True).mean()
w["r_med"] = p.rolling(5, min_periods=1, center=True).median()
w["r_full"] = p.rolling(3).mean()
w["r_city"] = w.groupby("city").price.transform(lambda x: x.rolling(3, min_periods=1).mean())
w["r_city2"] = w.groupby("city").price.transform(lambda x: x.rolling(3, min_periods=1).median())
w["e_mean"] = p.expanding().mean()
w["e_std"] = p.expanding().std()
w["e_med"] = p.expanding().median()
w["ewm"] = p.ewm(span=5).mean()
w["ewm_city"] = w.groupby("city").price.transform(lambda x: x.ewm(span=3).mean())
save(w, "windows.csv")

# running values and changes
w = base.copy()
q = w.qty
w["c_sum"] = q.cumsum()
w["c_min"] = q.cummin()
w["c_max"] = q.cummax()
w["c_prod"] = (q / 4).cumprod()
w["c_city"] = w.groupby("city").qty.cumsum()
w["shift"] = q.shift(2)
w["shift_up"] = w.city.shift(-1)
w["shift_city"] = w.groupby("city").price.shift(1)
w["diff"] = p.diff()
w["diff_up"] = p.diff(-2)
w["diff_city"] = w.groupby("city").price.diff()
w["pct"] = p.pct_change(fill_method=None)
w["pct_city"] = w.groupby("city").price.transform(lambda x: x.pct_change(fill_method=None))
save(w, "running.csv")

w = base.copy()
for m in ("average", "min", "max", "first", "dense"):
    w["k_" + m] = q.rank(method=m)
w["k_down"] = p.rank(ascending=False)
w["k_city"] = w.groupby("city").qty.rank()
w["k_text"] = w.city.rank(method="min")
save(w, "ranks.csv")

# missing values
save(base.ffill(), "forward.csv")
save(base.bfill(limit=1), "back.csv")
save(base.assign(price=p.interpolate(), qty=q.interpolate()), "linear.csv")
save(base.assign(price=p.interpolate(limit=1)), "linear1.csv")
x = base.copy()
x["price"] = x.groupby("city").price.ffill().where(x.city.notna(), x.price)  # (pandas drops those rows' values)
save(x, "forward_city.csv")

# statistics
num = ["price", "qty", "stars"]
save(s[num].corr().reset_index(), "corr.csv")
save(s[num].corr(method="spearman").reset_index(), "spearman.csv")
save(s[num].cov().reset_index(), "cov.csv")
save(pd.DataFrame({"q": [p.quantile(0.1), p.var(), q.prod(), p.quantile(0.975), q.mode()[0], p.std()]}), "stat.csv")
g = s.groupby("city")
save(
    g.agg(
        price_var=("price", "var"),
        price_last=("price", "last"),
        kind_last=("kind", "last"),
        stars_prod=("stars", "prod"),
        stars_mode=("stars", lambda x: x.mode()[0]),
        kind_mode=("kind", lambda x: x.mode()[0]),
        price_p90=("price", lambda x: x.quantile(0.9)),
        kind_join=("kind", ", ".join),
    ).reset_index(),
    "groups.csv",
)
t = base.copy()
t["price_mean"] = g.price.transform("mean")
t["most"] = g.qty.transform("max")
t["kind_nunique"] = s.groupby("city").kind.transform("nunique")
save(t, "transform.csv")
d = s[["city", "kind"]].describe().astype(str).reset_index()
save(d, "describe_text.csv")
vc = s.kind.value_counts()
save(pd.DataFrame({"kind": vc.index, "count": vc.values, "share": vc.values / vc.sum()}), "counts.csv")

# bins
b = base[["id", "price", "qty"]].copy()
b["four"] = pd.cut(p, 4)
b["left"] = pd.cut(p, 3, right=False)
b["edges"] = pd.cut(p, [0, 50, 100.5, 200])
b["names"] = pd.cut(p, [0, 50, 100, 1000], labels=["low", "middle", "high"])
b["codes"] = pd.cut(q, [0, 2, 5, 8], labels=False)
b["quart"] = pd.qcut(p, 4)
b["tenth"] = pd.qcut(p, 10, labels=False)
b["small"] = pd.cut(p / 1e5, 3)
b["three"] = pd.qcut(s.id, 3)
# (here a whole edge has no ".0")
for k in ("four", "left", "edges", "quart", "small", "three"):
    b[k] = b[k].astype(object).map(lambda v: re.sub(r"\.0(?=[,\])])", "", str(v)), na_action="ignore")
save(b, "bins.csv")


# other shapes
def flatten(t):
    t.columns = ["_".join(str(k) for k in c) if isinstance(c, tuple) else str(c) for c in t.columns]
    return t.reset_index()


save(flatten(s.pivot_table(index="city", columns="kind", values="price", aggfunc="mean")), "pivot.csv")
save(flatten(s.pivot_table(index="city", columns="kind", values="qty", aggfunc="sum", margins=True)), "pivot_all.csv")
v = s.assign(year=s.day.dt.year)
t = v.pivot_table(index=["year", "kind"], columns="city", values="qty", aggfunc=["sum", "max"])
t.columns = [f"qty_{a}_{b}" for a, b in t.columns]
save(t.reset_index(), "pivot_two.csv")
save(flatten(pd.crosstab(s.city, s.kind)), "cross.csv")
save(flatten(pd.crosstab(s.city, s.kind, margins=True)), "cross_all.csv")
for nm, k in (("all", "all"), ("row", "index"), ("col", "columns")):
    save(flatten(pd.crosstab(s.city, s.kind, normalize=k)), f"cross_{nm}.csv" if nm != "all" else "cross_all_share.csv")
head = flat.head(12)[["id", "city", "price", "qty"]]
save(head.melt(id_vars=["id"], value_vars=["price", "qty"]), "melt.csv")
save(head.melt(id_vars=["id", "city"], var_name="what", value_name="much"), "melt_names.csv")
st = head.set_index("id")[["price", "qty"]].stack().reset_index()
st.columns = ["id", "variable", "value"]
save(st, "stack.csv")
t = head.set_index("id")[["price", "qty"]].T.reset_index().rename(columns={"index": "column"})
save(t, "transpose.csv")

# joins
owners = pd.DataFrame({"town": ["Phuket", "Bangkok", "Hat Yai", "Phuket"], "id": [7, 8, 9, 10], "boss": ["Ann", "Bob", "Cee", "Dan"]})
save(owners, "owners.csv")
r = head.merge(owners.rename(columns={"town": "city"}), on="city", how="right", suffixes=("_x", "_y"))
save(r, "right.csv")
r = head.merge(owners, left_on="city", right_on="town", how="left", suffixes=("_x", "_y")).drop(columns="town")
save(r, "named_keys.csv")
save(head[head.city.isin(owners.town)], "semi.csv")
save(head[~head.city.isin(owners.town)], "anti.csv")
c = head[["id", "city"]].head(3).merge(owners[["town", "id"]], how="cross")
save(c, "crossed.csv")
save(pd.concat([head[["id", "city"]], owners]), "outer.csv")
save(pd.concat([head[["id", "city"]], owners], join="inner"), "inner.csv")
save(flat.drop_duplicates(["city", "kind"], keep="last"), "dup_last.csv")
save(flat.drop_duplicates(["city", "stars"], keep=False), "dup_none.csv")

# dates
D = s.day
e = pd.DataFrame({"id": s.id, "day": flat.day})
e["y"] = D.dt.year
e["m"] = D.dt.month
e["d"] = D.dt.day
e["wd"] = D.dt.dayofweek + 1
e["wk"] = D.dt.isocalendar().week.astype(int)
e["q"] = D.dt.quarter
e["yd"] = D.dt.dayofyear
e["gap"] = (D - D.shift(1)).dt.days
e["plus"] = (D + pd.DateOffset(days=45)).dt.strftime("%Y-%m-%d")
e["later"] = (D + pd.DateOffset(months=3)).dt.strftime("%Y-%m-%d")
e["before"] = (D - pd.DateOffset(months=14)).dt.strftime("%Y-%m-%d")
e["long"] = D.dt.strftime("%A %d %B %Y")
e["short"] = D.dt.strftime("%a %d-%b-%y")
save(e, "dates.csv")
i = s.set_index("day")
for nm, rule in (("day", "D"), ("week", "W-MON"), ("month", "MS"), ("quarter", "QS"), ("year", "YS")):
    r = i.resample(rule, closed="left", label="left")
    t = pd.DataFrame({"price_sum": r.price.sum(), "price_mean": r.price.mean(), "n": r.id.count(), "kind_first": r["kind"].first()}).reset_index()
    t["day"] = t.day.dt.strftime("%Y-%m-%d")
    save(t, f"by_{nm}.csv")
h = pd.DataFrame({"at": pd.Timestamp("2024-02-28 21:10:00") + pd.to_timedelta(np.cumsum(rng.integers(5, 140, 25)), unit="min"), "v": rng.integers(1, 50, 25)})
r = h.set_index("at").v.resample("h").sum().reset_index()
save(h, "times.csv")
save(r, "by_hour.csv")

# texts
c = s.code
x = pd.DataFrame({"id": s.id, "code": c})
x["up"] = c.str.upper()
x["low"] = c.str.lower()
x["title"] = c.str.title()
x["len"] = c.str.len()
x["left3"] = c.str[:3]
x["right2"] = c.str[-2:]
x["mid"] = c.str[1:4]
x["dash"] = c.str.replace("-", "::", regex=False)
x["part"] = c.str.split("-").str[1]
x["last"] = c.str.split("/").str[-1]
x["has"] = (c.str.contains("yy", regex=False) == True).astype(int)
x["starts"] = (c.str.startswith("ab") == True).astype(int)
x["ends"] = (c.str.endswith("x") == True).astype(int)
x["num"] = pd.to_numeric(c.str.extract(r"(\d+)")[0])
x["word"] = c.str.extract(r"^([A-Za-z ]+)-")[0]
x["match"] = (c.str.contains(r"-[0-4]\d\d/x$") == True).astype(int)
x["re"] = c.str.replace(r"\d+", "#", regex=True)
x["pad"] = s.id.astype(str).str.zfill(5)
x["padr"] = s.kind.str.ljust(8, ".")
x["label"] = s.kind + " x" + s.qty.map(lambda v: None if np.isnan(v) else str(int(v)))
x["size"] = np.select([s.price >= 150, s.price >= 80], ["big", "middle"], "small")
x["net"] = s.price.fillna(0).clip(20, 180)
save(x, "texts.csv")

with open(os.path.join(here, "..", "cases", "features.in"), "w", encoding="utf-8", newline="\n") as f:
    for name, text in files:
        f.write(f"#file {name}\n{text}")
    f.write("#end\n")
print(len(files), "tables")
