# Sharia Life Insurance Monitor

[English](README.md) | Bahasa Indonesia

Brief singkat tentang pasar asuransi jiwa syariah di Indonesia, Januari 2024 sampai September 2026, dari statistik publik OJK.

**Tools:** Python (pandas, openpyxl, python-pptx), PowerPoint

**Brief (8 slide):** [PDF (Bahasa Indonesia)](brief.id.pdf) | [PDF (English)](brief.pdf) | [PowerPoint](brief.id.pptx)

## Angka utama

| | Jan–Sep 2025 | Jan–Sep 2026 | Perubahan |
|---|---|---|---|
| Kontribusi syariah | Rp16,7 triliun | Rp14,3 triliun | -14,1% |
| Premi asuransi jiwa konvensional | Rp116,2 triliun | Rp127,3 triliun | +9,6% |
| Pangsa syariah | 12,6% | 10,1% | -2,4 poin |
| Penarikan sebelum jatuh tempo, % kontribusi | 49% | 15% | |
| Penarikan saat jatuh tempo, % kontribusi | 15% | 37% | |
| Laba setelah pajak | Rp275 miliar | Rp426 miliar | |
| Total hasil seluruh dana | Rp388 miliar | -Rp857 miliar | |

## Temuan

1. **Pangsa syariah turun.** Premi konvensional tumbuh lagi, kontribusi syariah tidak.
2. **Dua bulan besar menjelaskan sebagian besar penurunan.** Desember 2024 (Rp5,3 triliun) dan Januari 2025 (Rp3,4 triliun) tidak terulang. Tanpa Januari, syariah turun 4,3% di 2026, sedangkan konvensional tumbuh 10,4%.
3. **Dana yang ditarik sebelum jatuh tempo berkurang.** Penarikan sebelum dan saat jatuh tempo, kalau digabung, turun 29%, dari Rp10,6 triliun ke Rp7,5 triliun. Keduanya bergerak berlawanan arah, jadi sebagian bisa berasal dari perubahan cara pelaporan.
4. **Laba membaik, total hasilnya tidak.** Pendapatan komprehensif lain -Rp1.283 miliar membuatnya jadi rugi.

![Kontribusi per bulan](images/monthly.id.png)

![Pertumbuhan dan pangsa](images/growth-share.id.png)

## Data

| Sumber | Dipakai untuk |
|---|---|
| [Portal Data OJK](https://data.ojk.go.id/SJKPublic), dataset 44, 45, 81, dan 82, asuransi jiwa saja | Semua angka di brief (`data/ojk_portal_life.csv`) |
| Statistik Asuransi OJK (Excel), Des 2024 dan Jul 2025 | Pembanding untuk data portal |
| Total AAJI 2025 dan Jan–Sep 2026, dari berita | Cek dari luar atas angka total |

## Pengecekan data

| Cek | Hasil |
|---|---|
| Syariah ditambah konvensional (OJK) vs total AAJI | Selisih di bawah 0,3% (`output/aaji_check.csv`) |
| Oktober 2026 | Premi, klaim, dan beban turun bersamaan, jadi kemungkinan ada perusahaan yang belum melapor. Brief berhenti di September (`output/october_check.csv`) |
| Portal vs file Excel lama | Beberapa bulan di 2024 dan Mei 2025 direvisi (`output/revisions.csv`). Semua angka memakai portal |

## Cara menjalankan

```
pip install -r requirements.txt
python consolidate.py   # butuh file Excel OJK di raw/
python analysis.py
python deck.py
```

File Excel tidak disertakan di repo. Unduh dari ojk.go.id (Statistik Asuransi).

## Keterbatasan

- Hanya angka total industri, tidak ada data per perusahaan.
- Kontribusi syariah dan premi konvensional adalah pos yang berbeda, jadi pangsanya adalah perkiraan yang mendekati.
- Angka 2025 dan 2026 masih bisa direvisi OJK.

## Penulis

Reza Luthfi Akbar, [rezaluthfi.space](https://rezaluthfi.space)
