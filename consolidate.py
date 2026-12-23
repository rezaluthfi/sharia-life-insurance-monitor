"""Combine OJK monthly insurance statistics (life insurance, sharia and conventional) into one table.

Put the OJK Excel files in raw/ and run: python consolidate.py
"""
import glob
import re

import openpyxl
import pandas as pd

MONTHS = {"januari": 1, "februari": 2, "maret": 3, "april": 4, "mei": 5, "juni": 6, "juli": 7,
          "agustus": 8, "september": 9, "oktober": 10, "november": 11, "desember": 12}
SHEETS = {
    "IS-Syaria Life Insurance": ("Sharia", "Income statement"),
    "IS-Life Insurance": ("Conventional", "Income statement"),
    "FP-Syaria Life Insurance": ("Sharia", "Financial position"),
    "FP-Life Insurance": ("Conventional", "Financial position"),
}


def read_file(path):
    year = int(re.search(r"(20\d\d)", path).group(1))
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rows = []
    for sheet, (segment, statement) in SHEETS.items():
        data = list(wb[sheet].iter_rows(values_only=True))
        header = next(r for r in data if r[0] == "No" and r[1] == "Akun")
        cols = {}
        for i, c in enumerate(header):
            name = str(c).split("/")[0].strip().lower() if c else ""
            if name in MONTHS:
                cols[i] = MONTHS[name]
        for r in data:
            if isinstance(r[0], (int, float)) and r[0] > 0 and isinstance(r[1], str):
                for i, m in cols.items():
                    if isinstance(r[i], (int, float)):
                        rows.append([segment, statement, int(r[0]), r[1].strip(), pd.Timestamp(year, m, 1), r[i]])
    return rows


rows = []
for f in sorted(glob.glob("raw/*.xlsx")):
    rows += read_file(f)
df = pd.DataFrame(rows, columns=["segment", "statement", "no", "account", "month", "value_m"])
df = df.drop_duplicates(["segment", "statement", "no", "month"], keep="last").sort_values(["segment", "statement", "no", "month"])

# income statement figures are year to date, so the monthly figure is the difference with the month before
ytd = df.statement == "Income statement"
df["month_value_m"] = df.value_m
df.loc[ytd, "month_value_m"] = df[ytd].groupby(["segment", "no", df[ytd].month.dt.year]).value_m.diff().fillna(df[ytd].value_m)
df.to_csv("output/life_insurance_monthly.csv", index=False)

# checks: year to date totals should not go down, balances should not jump and fall back
checks = []
for (seg, no), g in df[ytd].groupby(["segment", "no"]):
    if g.account.iloc[0].lower().startswith(("kontribusi tabarru", "pendapatan premi", "klaim bruto", "klaim dan manfaat")):
        for _, r in g[g.month_value_m < 0].iterrows():
            checks.append([seg, r.account, r.month.date(), "year to date total went down", round(r.month_value_m / 1e3)])
for (seg, no), g in df[~ytd].groupby(["segment", "no"]):
    if g.account.iloc[0].upper() == "JUMLAH ASET":
        chg = g.value_m.pct_change()
        for i in range(1, len(g) - 1):
            if chg.iloc[i] > 0.05 and chg.iloc[i + 1] < -0.05:
                r = g.iloc[i]
                checks.append([seg, r.account, r.month.date(), "jump of more than 5% that reverses next month", round((r.value_m - g.value_m.iloc[i - 1]) / 1e3)])
checks = pd.DataFrame(checks, columns=["segment", "account", "month", "issue", "change_bn"])
checks.to_csv("output/data_checks.csv", index=False)

print(f"{len(df):,} rows, {df.month.min():%b %Y} to {df.month.max():%b %Y}")
print(checks.to_string(index=False))
