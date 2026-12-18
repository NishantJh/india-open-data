"""Build derived month-end CSVs for the macro deck from the user's Bloomberg exports.

Inputs (in dataupload/ on main of NishantJh/india-open-data): AIstocks, FX, equityindices, yields.
Plus /mnt/user-data/uploads (NSDL AUC .xls HTML files, Bank_credit_-_deposit_data.xlsx) if present.
Run: python3 -I build_series.py <dataupload_dir> <out_dir>
Last good date for all series: 2026-12-17 (18 Dec US/EU rows are copies of 17 Dec).
"""
import glob
import io
import re
import sys

import pandas as pd

src, out = sys.argv[1], sys.argv[2]
END = pd.Timestamp("2026-12-17")


def load(name):
    d = pd.read_csv(f"{src}/{name}", sep="\t", skiprows=[1], index_col=0)
    d.index = pd.to_datetime(d.index, format="%d-%m-%Y", errors="coerce")
    d = d[d.index.notna()].apply(pd.to_numeric, errors="coerce").sort_index()
    return d.loc[:END]


eq, ai, yl = load("equityindices"), load("AIstocks"), load("yields")
base = pd.Timestamp("2024-12-31")
# Rebased index levels (31 Dec 2024 = 100), month-end plus last day
reb = (eq.loc[base:] / eq.loc[:base].iloc[-1] * 100).resample("ME").last()
reb.to_csv(f"{out}/indices_rebased_monthend.csv")
(eq.loc[base:] / eq.loc[:base].iloc[-1] * 100).to_csv(f"{out}/indices_rebased_daily.csv")
yl.resample("ME").last().loc["2024-12-31":].to_csv(f"{out}/yields_monthend.csv")
ai.resample("ME").last().loc["2024-12-31":].to_csv(f"{out}/aistocks_monthend.csv")

# FX file has three side-by-side blocks: 6M fwd premium, 1Y fwd premium, INR spot
fx = pd.read_csv(f"{src}/FX", sep="\t", skiprows=2, header=None)


def blk(i):
    s = fx[[i, i + 1]].dropna()
    s.columns = ["d", "v"]
    s["d"] = pd.to_datetime(s["d"], format="%d-%m-%Y")
    return s.set_index("d")["v"].sort_index().loc[:END]


m = pd.concat([blk(6).rename("usdinr"), blk(0).rename("prem_6m"), blk(3).rename("prem_1y")], axis=1)
m.resample("ME").last().to_csv(f"{out}/fx_monthend.csv")
m.to_csv(f"{out}/fx_daily.csv")

# NSDL AUC category wise (HTML disguised as .xls): total equity AUC, Rs crore
rows = []
for f in sorted(glob.glob("/mnt/user-data/uploads/*Reports_*.xls")):
    h = open(f, encoding="utf-8", errors="ignore").read()
    mo = re.search(r"AUC category wise data - (\w+ \d{4})", h)
    t = pd.read_html(io.StringIO(h))[0].iloc[-1]
    rows.append((pd.to_datetime(mo.group(1)).strftime("%Y-%m"), t.iloc[2], t.iloc[3], t.iloc[-1]))
if rows:
    pd.DataFrame(sorted(rows), columns=["month", "equity_auc_cr", "debt_gen_cr", "total_auc_cr"]).to_csv(
        f"{out}/nsdl_fpi_auc_totals.csv", index=False
    )
print("done")
