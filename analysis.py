"""Summary tables for the brief, from data/ojk_portal_life.csv (OJK Portal Data, life insurers only).

Income statement figures are year to date. Run consolidate.py first to compare the portal with the older OJK Excel files.
"""
import pandas as pd

df = pd.read_csv("data/ojk_portal_life.csv")
LAST = "2026-09"  # October 2026 is on the portal but looks incomplete, see october_check
PREV = "2025-09"

ytd = df[df.statement == "Income statement"].pivot(index="month", columns=["segment", "account"], values="value_m") / 1e6
assets = df[df.statement == "Financial position"].pivot(index="month", columns="segment", values="value_m") / 1e6
sh, cv = ytd["Sharia"], ytd["Conventional"]
year = ytd.index.str[:4]
monthly = ytd.groupby(year).diff().fillna(ytd)

CONTR, PREM = "Kontribusi Bruto", "Pendapatan Premi"
EARLY, MATURE = "Penarikan Dana Investasi Peserta (belum jatuh tempo)", "Penarikan Dana Investasi Peserta (jatuh tempo)"

assert (sh[CONTR] - sh["Kontribusi Reasuransi"] - sh["Kontribusi Neto"]).abs().max() < 0.001
total_gap = (sh["Laba Setelah Pajak"] + sh["Pendapatan Komprehensif Lain"] - sh["Jumlah Kinerja Seluruh Dana"]).abs()
assert total_gap[[PREV, LAST]].max() < 0.001

rows = {}
for m in ["2024-12", "2025-12", PREV, LAST]:
    c, p = sh.at[m, CONTR], cv.at[m, PREM]
    rows[m] = {
        "sharia_contributions_tn": c,
        "conventional_premiums_tn": p,
        "sharia_share": c / (c + p),
        "claims_pct": sh.at[m, "Klaim Bruto"] / c,
        "maturity_pct": sh.at[m, MATURE] / c,
        "early_pct": sh.at[m, EARLY] / c,
        "early_tn": sh.at[m, EARLY],
        "maturity_tn": sh.at[m, MATURE],
        "profit_after_tax_bn": sh.at[m, "Laba Setelah Pajak"] * 1e3,
        "oci_bn": sh.at[m, "Pendapatan Komprehensif Lain"] * 1e3,
        "total_result_bn": sh.at[m, "Jumlah Kinerja Seluruh Dana"] * 1e3,
        "sharia_assets_tn": assets.at[m, "Sharia"],
        "sharia_asset_share": assets.at[m, "Sharia"] / assets.loc[m].sum(),
    }
summary = pd.DataFrame(rows)
summary.round(4).to_csv("output/summary.csv")


def growth(s, a, b, skip_january=False):
    if skip_january:
        return (s[b] - s[b[:4] + "-01"]) / (s[a] - s[a[:4] + "-01"]) - 1
    return s[b] / s[a] - 1


g = pd.DataFrame({
    "Sharia": {
        "2025 vs 2024": growth(sh[CONTR], "2024-12", "2025-12"),
        "Jan-Sep 2026 vs 2025": growth(sh[CONTR], PREV, LAST),
        "Feb-Sep 2026 vs 2025": growth(sh[CONTR], PREV, LAST, True),
    },
    "Conventional": {
        "2025 vs 2024": growth(cv[PREM], "2024-12", "2025-12"),
        "Jan-Sep 2026 vs 2025": growth(cv[PREM], PREV, LAST),
        "Feb-Sep 2026 vs 2025": growth(cv[PREM], PREV, LAST, True),
    },
})
g.round(4).to_csv("output/growth.csv")

# October 2026 against the average month of Jan-Sep 2026: every line drops at once, claims and redemptions included
oct_check = pd.DataFrame([
    [seg, acc, monthly.at["2026-10", (seg, acc)], ytd.at[LAST, (seg, acc)] / 9]
    for seg, acc in [("Conventional", PREM), ("Conventional", "Klaim dan Manfaat Dibayar"), ("Conventional", "Klaim Penebusan Unit"),
                     ("Sharia", CONTR), ("Sharia", "Klaim Bruto"), ("Sharia", "Beban Umum dan Administrasi Lainnya")]
], columns=["segment", "account", "oct_2026_tn", "average_month_tn"])
oct_check["difference"] = oct_check.oct_2026_tn / oct_check.average_month_tn - 1
oct_check.round(4).to_csv("output/october_check.csv", index=False)

# AAJI reports sharia and conventional together, so it is an outside check on the totals
AAJI = {"2025-12": 181.27, LAST: 141.93}
aaji = pd.DataFrame({"ojk_tn": {m: sh.at[m, CONTR] + cv.at[m, PREM] for m in AAJI}, "aaji_tn": AAJI})
aaji["difference"] = aaji.ojk_tn / aaji.aaji_tn - 1
aaji.round(4).to_csv("output/aaji_check.csv")

# older Excel files against the portal
xl = pd.read_csv("output/life_insurance_monthly.csv")
xl["month"] = xl.month.str[:7]
KEYS = {("Sharia", "Income statement", 1): CONTR, ("Sharia", "Income statement", 8): "Klaim Bruto",
        ("Sharia", "Income statement", 11): MATURE, ("Sharia", "Income statement", 12): EARLY,
        ("Conventional", "Income statement", 1): PREM, ("Conventional", "Income statement", 10): "Klaim Penebusan Unit"}
rev = []
for (seg, st, no), acc in KEYS.items():
    a = xl[(xl.segment == seg) & (xl.statement == st) & (xl.no == no)].set_index("month").value_m / 1e6
    d = ytd[(seg, acc)].reindex(a.index) - a
    rev += [[seg, acc, m, a[m], ytd.at[m, (seg, acc)]] for m in a.index if abs(d[m]) > 0.001]
rev = pd.DataFrame(rev, columns=["segment", "account", "month", "excel_tn", "portal_tn"])
rev.round(3).to_csv("output/revisions.csv", index=False)

if __name__ == "__main__":
    for t in (summary, g, oct_check, aaji, rev[rev.account.isin([CONTR, PREM])]):
        print(t.round(4).to_string(), "\n")
    print("months where the reported total differs from profit + OCI:", total_gap[total_gap > 0.001].round(4).to_dict())
    print(monthly[("Sharia", CONTR)].round(3).to_dict())
