# Sharia Life Insurance Monitor

English | [Bahasa Indonesia](README.id.md)

A short market brief on sharia life insurance in Indonesia, January 2024 to September 2026, based on public OJK statistics.

**Tools:** Python (pandas, openpyxl, python-pptx), PowerPoint

**Brief (8 slides):** [PDF (English)](brief.pdf) | [PDF (Bahasa Indonesia)](brief.id.pdf) | [PowerPoint](brief.pptx)

## Key numbers

| | Jan–Sep 2025 | Jan–Sep 2026 | Change |
|---|---|---|---|
| Sharia contributions | Rp16.7 tn | Rp14.3 tn | -14.1% |
| Conventional life premiums | Rp116.2 tn | Rp127.3 tn | +9.6% |
| Sharia share of life premiums | 12.6% | 10.1% | -2.4 pt |
| Withdrawals before maturity, % of contributions | 49% | 15% | |
| Withdrawals at maturity, % of contributions | 15% | 37% | |
| Profit after tax | Rp275 bn | Rp426 bn | |
| Total result, all funds | Rp388 bn | -Rp857 bn | |

## Findings

1. **Sharia is losing share.** Conventional life premiums are growing again, sharia contributions are not.
2. **Two large months explain most of the drop.** December 2024 (Rp5.3 tn) and January 2025 (Rp3.4 tn) were not repeated. Without January, sharia fell 4.3% in 2026 while conventional grew 10.4%.
3. **Less money leaves before maturity.** Withdrawals before and at maturity together fell 29%, from Rp10.6 tn to Rp7.5 tn. The two lines moved in opposite directions, so part of this could be a change in reporting.
4. **Profit improved, the total result did not.** Other comprehensive income of -Rp1,283 bn turned it into a loss.

![Contributions per month](images/monthly.png)

![Growth and share](images/growth-share.png)

## Data

| Source | Used for |
|---|---|
| [OJK Portal Data](https://data.ojk.go.id/SJKPublic), datasets 44, 45, 81 and 82, life insurers only | All figures in the brief (`data/ojk_portal_life.csv`) |
| OJK Statistik Asuransi (Excel), Dec 2024 and Jul 2025 | Comparison with the portal |
| AAJI totals for 2025 and Jan–Sep 2026, as reported by the press | Outside check on the totals |

## Data checks

| Check | Result |
|---|---|
| OJK sharia plus conventional against AAJI totals | Within 0.3% (`output/aaji_check.csv`) |
| October 2026 | Premiums, claims and expenses all drop at once, so some insurers have probably not reported. The brief stops at September (`output/october_check.csv`) |
| Portal against the older Excel files | Some 2024 months and May 2025 were revised (`output/revisions.csv`). The portal is used throughout |

## How to run

```
pip install -r requirements.txt
python consolidate.py   # needs the OJK Excel files in raw/
python analysis.py
python deck.py
```

The Excel files are not in the repo. Download them from ojk.go.id (Statistik Asuransi).

## Limitations

- Industry totals only, no company figures.
- Sharia contributions and conventional premiums are different accounts, so the share is a close estimate.
- 2025 and 2026 figures can still be revised by OJK.

## Author

Reza Luthfi Akbar, [rezaluthfi.space](https://rezaluthfi.space)
