"""Build brief.pptx (English) and brief.id.pptx (Indonesian) from the tables in output/. Run consolidate.py and analysis.py first."""
import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from analysis import CONTR, LAST, PREV, aaji, g, monthly, oct_check, summary as S

RED, INK, GREY, MID, WHITE, LINE = "C8102E", "2B2B2B", "7F7F7F", "BFBFBF", "FFFFFF", "D9D9D9"
FONT = "Arial"
rgb = RGBColor.from_string
LANG = "en"


def L(en, idn):
    return en if LANG == "en" else idn


def num(t):
    """Indonesian uses a comma for decimals and a dot for thousands."""
    return t if LANG == "en" else t.translate(str.maketrans(",.", ".,"))


pct = lambda v, d=0: num(f"{v * 100:.{d}f}%").replace("-", "\u2212")
chg = lambda v: ("+" if v > 0 else "") + pct(v, 1)
tn = lambda v: "Rp" + num(f"{v:.1f}") + L(" tn", " T")
bn = lambda v: ("\u2212" if v < 0 else "") + "Rp" + num(f"{abs(v):,.0f}") + L(" bn", " M")
sh = monthly[("Sharia", CONTR)]


def text(s, x, y, w, h, paras, size=13, color=INK, bold=False, align=PP_ALIGN.LEFT, bullets=False, name=None):
    b = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    b.name = name or b.name
    tf = b.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, t in enumerate(paras if isinstance(paras, list) else [paras]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if i:
            p.space_before = Pt(9)
        if bullets:
            pp = p._p.get_or_add_pPr()
            pp.set("marL", "171450")
            pp.set("indent", "-171450")
            bu = pp.makeelement(qn("a:buChar"), {"char": "•"})
            pp.append(bu)
        r = p.add_run()
        r.text = t
        r.font.name, r.font.size, r.font.bold = FONT, Pt(size), bold
        r.font.color.rgb = rgb(color)


def slide(prs, title, note):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    text(s, 0.6, 0.45, 12.1, 1.0, title, size=24, bold=True, name="Title")
    text(s, 0.6, 7.0, 11.2, 0.3, note, size=9, color=GREY, name="Source")
    text(s, 12.2, 7.0, 0.5, 0.3, str(len(prs.slides)), size=9, color=GREY, align=PP_ALIGN.RIGHT, name="Page")
    return s


def label(s, x, y, w, t):
    text(s, x, y, w, 0.3, t, size=11, color=GREY, bold=True)


def comment(s, items, y=1.7):
    label(s, 9.1, y, 3.6, L("Comment", "Catatan"))
    text(s, 9.1, y + 0.4, 3.6, 4.6, items, size=12, bullets=True, name="Comment")


def text_labels(plot, series, fmt, size, color):
    """Write labels as text, because the number format follows the computer's language."""
    for ser, (_, vals) in zip(plot.series, series):
        for i, v in enumerate(vals):
            t = num(f"{abs(v):,.1f}" if "0.0" in fmt else f"{abs(v):,.0f}") + ("%" if "%" in fmt else "")
            t = ("\u2212" if v < 0 else "+" if fmt.startswith("+") else "") + t
            tf = ser.points[i].data_label.text_frame
            r = tf.paragraphs[0].add_run()
            r.text = t
            r.font.name, r.font.size = FONT, Pt(size)
            r.font.color.rgb = rgb(color)


def chart(s, kind, cats, series, box, colors, fmt, legend=True, size=11, label_color=INK, gap=60, overlap=None):
    cd = CategoryChartData()
    cd.categories = cats
    for n, v in series:
        cd.add_series(n, v)
    ch = s.shapes.add_chart(kind, *[Inches(v) for v in box], cd).chart
    ch.has_title = False
    ch.font.name, ch.font.size = FONT, Pt(size)
    ch.font.color.rgb = rgb(INK)
    ch.has_legend = legend
    if legend:
        ch.legend.position, ch.legend.include_in_layout = XL_LEGEND_POSITION.TOP, False
    p = ch.plots[0]
    p.gap_width = gap
    if overlap is not None:
        p.overlap = overlap
    for ser, c in zip(p.series, colors):
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = rgb(c)
        ser.invert_if_negative = False
    p.has_data_labels = True
    d = p.data_labels
    d.show_value = True
    d.number_format, d.number_format_is_linked = fmt, False
    d.font.size = Pt(size)
    d.font.color.rgb = rgb(label_color)
    if LANG != "en":
        text_labels(p, series, fmt, size, label_color)
    ch.value_axis.visible = False
    ch.value_axis.has_major_gridlines = False
    ch.category_axis.format.line.color.rgb = rgb(MID)
    ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    return ch


def table(s, x, y, widths, rows, row_h, size=12, right=()):
    t = s.shapes.add_table(len(rows), len(widths), Inches(x), Inches(y), Inches(sum(widths)), Inches(row_h * len(rows))).table
    t._tbl.tblPr.find(qn("a:tableStyleId")).text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # no style, no grid
    for j, w in enumerate(widths):
        t.columns[j].width = Inches(w)
    for i, row in enumerate(rows):
        t.rows[i].height = Inches(row_h)
        for j, v in enumerate(row):
            c = t.cell(i, j)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.margin_left = c.margin_right = Inches(0.1)
            c.margin_top = c.margin_bottom = Inches(0.04)
            r = c.text_frame.paragraphs[0].add_run()
            r.text = v
            r.font.name, r.font.size = FONT, Pt(size)
            r.font.bold = i == 0 or j == 0
            r.font.color.rgb = rgb(GREY if i == 0 else INK)
            if j in right:
                c.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
            tc = c._tc.get_or_add_tcPr()
            ln = tc.makeelement(qn("a:lnB"), {"w": "9525"})
            fill = ln.makeelement(qn("a:solidFill"), {})
            fill.append(fill.makeelement(qn("a:srgbClr"), {"val": LINE}))
            ln.append(fill)
            tc.insert(0, ln)


a, b = S[PREV], S[LAST]
early, full = "Jan-Sep 2026 vs 2025", "2025 vs 2024"
exj = "Feb-Sep 2026 vs 2025"

def build(lang):
    global LANG
    LANG = lang
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    source = L("Source: OJK Portal Data, life insurers only, year to date. Sharia covers sharia life insurers and sharia units. October 2026 is left out (slide 7).",
               "Sumber: Portal Data OJK, asuransi jiwa saja, kumulatif sejak Januari. Syariah mencakup perusahaan penuh syariah dan unit syariah. T = triliun, M = miliar. Oktober 2026 tidak dipakai (slide 7).")

    # 1. title
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg.name = "Background"
    bg.fill.solid()
    bg.fill.fore_color.rgb = rgb(RED)
    bg.line.fill.background()
    text(s, 0.8, 2.3, 11, 1.8, L("Sharia life insurance is losing share while conventional premiums grow", "Pangsa asuransi jiwa syariah turun saat premi konvensional tumbuh"), size=36, color=WHITE, bold=True, name="Title")
    text(s, 0.8, 4.3, 11, 0.4, L("Indonesia, January 2024 to September 2026, based on OJK insurance statistics", "Indonesia, Januari 2024 sampai September 2026, dari statistik asuransi OJK"), size=16, color=WHITE)
    text(s, 0.8, 6.6, 11, 0.3, L("Reza Luthfi Akbar  |  December 2026", "Reza Luthfi Akbar  |  Desember 2026"), size=12, color=WHITE)

    # 2. summary
    s = slide(prs, L(f"Sharia contributions fell {pct(abs(g.at[early, 'Sharia']), 1)} in Jan–Sep 2026 while conventional premiums grew {pct(g.at[early, 'Conventional'], 1)}", f"Kontribusi syariah turun {pct(abs(g.at[early, 'Sharia']), 1)} di Jan–Sep 2026, sedangkan premi konvensional tumbuh {pct(g.at[early, 'Conventional'], 1)}"), source)
    rows = [["", "Jan–Sep 2025", "Jan–Sep 2026", L("What it means", "Artinya")],
            [L("Sharia contributions", "Kontribusi syariah"), tn(a.sharia_contributions_tn), tn(b.sharia_contributions_tn), L(f"Down {pct(abs(g.at[early, 'Sharia']), 1)}. Most of the drop is January, when 2025 was unusually high", f"Turun {pct(abs(g.at[early, 'Sharia']), 1)}. Sebagian besar dari Januari, karena Januari 2025 sangat tinggi")],
            [L("Conventional life premiums", "Premi jiwa konvensional"), tn(a.conventional_premiums_tn), tn(b.conventional_premiums_tn), L(f"Up {pct(g.at[early, 'Conventional'], 1)}, so the market itself is growing", f"Naik {pct(g.at[early, 'Conventional'], 1)}, jadi pasarnya sendiri tumbuh")],
            [L("Sharia share of premiums", "Pangsa syariah dari premi"), pct(a.sharia_share, 1), pct(b.sharia_share, 1), L("Sharia is not sharing in the recovery", "Syariah belum ikut pulih")],
            [L("Withdrawals before maturity", "Penarikan sebelum jatuh tempo"), pct(a.early_pct), pct(b.early_pct), L("% of contributions. Withdrawals at maturity went the other way", "% dari kontribusi. Penarikan saat jatuh tempo justru naik")],
            [L("Profit after tax", "Laba setelah pajak"), bn(a.profit_after_tax_bn), bn(b.profit_after_tax_bn), L("Better than a year before", "Lebih baik dari tahun sebelumnya")],
            [L("Total result, all funds", "Total hasil, seluruh dana"), bn(a.total_result_bn), bn(b.total_result_bn), L(f"Other comprehensive income was {bn(b.oci_bn)}", f"Pendapatan komprehensif lain {bn(b.oci_bn)}")]]
    table(s, 0.6, 1.65, [3.0, 1.8, 1.8, 5.5], rows, 0.66, right=(1, 2))

    # 3. growth and share
    s = slide(prs, L("Conventional life insurance is growing again. Sharia is not", "Asuransi jiwa konvensional tumbuh lagi. Syariah belum"), source)
    label(s, 0.6, 1.7, 4.4, L("Change against the same period a year before", "Perubahan dari periode yang sama tahun lalu"))
    ch = chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, [L("Full year 2025", "Setahun penuh 2025"), "Jan–Sep 2026"],
               [(L("Sharia", "Syariah"), [round(g.at[k, "Sharia"] * 100, 1) for k in (full, early)]), (L("Conventional", "Konvensional"), [round(g.at[k, "Conventional"] * 100, 1) for k in (full, early)])],
               (0.5, 2.0, 4.6, 4.7), [RED, MID], '+0.0"%";\u22120.0"%"', overlap=-5)
    label(s, 5.4, 1.7, 3.3, L("Sharia share of life premiums", "Pangsa syariah dari premi jiwa"))
    ch = chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["2024", "2025", "Jan–Sep\n2025", "Jan–Sep\n2026"],
               [(L("Share", "Pangsa"), [round(S[m].sharia_share * 100, 1) for m in ("2024-12", "2025-12", PREV, LAST)])], (5.3, 2.35, 3.5, 4.35), [MID], '0.0"%"', legend=False)
    pt = ch.plots[0].series[0].points[3]
    pt.format.fill.solid()
    pt.format.fill.fore_color.rgb = rgb(RED)
    comment(s, [
        L(f"Conventional premiums rose from {tn(a.conventional_premiums_tn)} to {tn(b.conventional_premiums_tn)} in Jan–Sep. Sharia contributions fell from {tn(a.sharia_contributions_tn)} to {tn(b.sharia_contributions_tn)}.", f"Premi konvensional naik dari {tn(a.conventional_premiums_tn)} ke {tn(b.conventional_premiums_tn)} di Jan–Sep. Kontribusi syariah turun dari {tn(a.sharia_contributions_tn)} ke {tn(b.sharia_contributions_tn)}."),
        L(f"Sharia still holds {pct(b.sharia_asset_share, 1)} of life insurance assets, up from {pct(a.sharia_asset_share, 1)}. It is losing new money, not its existing base.", f"Syariah masih memegang {pct(b.sharia_asset_share, 1)} aset asuransi jiwa, naik dari {pct(a.sharia_asset_share, 1)}. Yang berkurang adalah dana baru, bukan aset yang sudah ada."),
        L("The two follow different accounts in the OJK reports, so read the share as a close estimate.", "Keduanya memakai pos yang berbeda di laporan OJK, jadi pangsa ini adalah perkiraan yang mendekati.")])

    # 4. monthly
    s = slide(prs, L("Two very large months, December 2024 and January 2025, explain most of the drop", "Dua bulan yang sangat besar, Desember 2024 dan Januari 2025, menjelaskan sebagian besar penurunan"), source)
    label(s, 0.6, 1.7, 8, L("Sharia contributions per month, Rp trillion", "Kontribusi syariah per bulan, Rp triliun"))
    mon = [m for m in sh.index if "2024-11" < m <= LAST]
    names = dict(zip(range(1, 13), L("Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec", "Jan Feb Mar Apr Mei Jun Jul Agu Sep Okt Nov Des").split()))
    ch = chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, [f"{names[int(m[5:])]}\n{m[2:4]}" for m in mon], [(L("Contributions", "Kontribusi"), [round(sh[m], 1) for m in mon])],
               (0.5, 2.0, 8.4, 4.8), [MID], "0.0", legend=False, size=10, gap=35)
    for i in (0, 1):
        p = ch.plots[0].series[0].points[i]
        p.format.fill.solid()
        p.format.fill.fore_color.rgb = rgb(RED)
    comment(s, [
        L(f"December 2024 brought in {tn(sh['2024-12'])}, against {tn(sh['2025-12'])} a year later. That is most of the {pct(abs(g.at[full, 'Sharia']), 1)} fall in 2025.", f"Desember 2024 mencatat {tn(sh['2024-12'])}, sedangkan setahun kemudian {tn(sh['2025-12'])}. Selisih ini sebagian besar dari penurunan {pct(abs(g.at[full, 'Sharia']), 1)} di 2025."),
        L(f"January 2025 brought in {tn(sh['2025-01'])}, against {tn(sh['2026-01'])} in January 2026.", f"Januari 2025 mencatat {tn(sh['2025-01'])}, sedangkan Januari 2026 {tn(sh['2026-01'])}."),
        L(f"Without January, sharia fell {pct(abs(g.at[exj, 'Sharia']), 1)} in 2026 while conventional grew {pct(g.at[exj, 'Conventional'], 1)}. The gap is still there, but it is a slow decline and not a collapse.", f"Tanpa Januari, syariah turun {pct(abs(g.at[exj, 'Sharia']), 1)} di 2026, sedangkan konvensional tumbuh {pct(g.at[exj, 'Conventional'], 1)}. Jaraknya tetap ada, tapi penurunannya pelan, bukan anjlok."),
        L("Public data does not show what was sold in those two months.", "Data publik tidak menunjukkan apa yang terjual di dua bulan itu.")])

    # 5. withdrawals
    s = slide(prs, L("Money leaving before maturity fell sharply, while withdrawals at maturity more than doubled", "Penarikan sebelum jatuh tempo turun tajam, sedangkan penarikan saat jatuh tempo naik lebih dari dua kali lipat"), source)
    label(s, 0.6, 1.7, 8, L("% of sharia contributions", "% dari kontribusi syariah"))
    ch = chart(s, XL_CHART_TYPE.BAR_STACKED, ["Jan–Sep 2026", "Jan–Sep 2025"],
               [(L("Claims", "Klaim"), [round(x.claims_pct * 100) for x in (b, a)]), (L("Withdrawn at maturity", "Ditarik saat jatuh tempo"), [round(x.maturity_pct * 100) for x in (b, a)]),
                (L("Withdrawn before maturity", "Ditarik sebelum jatuh tempo"), [round(x.early_pct * 100) for x in (b, a)])], (0.5, 2.0, 8.4, 4.6), ["595959", "9A9A9A", RED], '0"%"', label_color=WHITE, overlap=100)
    w0, w1 = a.early_tn + a.maturity_tn, b.early_tn + b.maturity_tn
    comment(s, [
        L(f"Before maturity: {tn(a.early_tn)} to {tn(b.early_tn)}. At maturity: {tn(a.maturity_tn)} to {tn(b.maturity_tn)}.", f"Sebelum jatuh tempo: {tn(a.early_tn)} ke {tn(b.early_tn)}. Saat jatuh tempo: {tn(a.maturity_tn)} ke {tn(b.maturity_tn)}."),
        L(f"Together they fell {pct(1 - w1 / w0)}, from {tn(w0)} to {tn(w1)}, which is more than the fall in contributions.", f"Kalau digabung, turun {pct(1 - w1 / w0)}, dari {tn(w0)} ke {tn(w1)}. Ini lebih besar dari penurunan kontribusi."),
        L("The two lines moved in opposite directions at the same time. Part of this could be a change in how insurers report them, so the combined figure is the safer one to use.", "Kedua pos bergerak berlawanan arah di waktu yang sama. Sebagian bisa berasal dari perubahan cara pelaporan, jadi angka gabungan lebih aman dipakai.")])

    # 6. result
    s = slide(prs, L("Profit improved, but other comprehensive income turned the total result into a loss", "Laba membaik, tapi pos di luar laba membuat total hasilnya rugi"), source)
    label(s, 0.6, 1.7, 8, L("Sharia life insurers, all funds, Rp billion", "Asuransi jiwa syariah, seluruh dana, Rp miliar"))
    keys = ("profit_after_tax_bn", "oci_bn", "total_result_bn")
    ch = chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, [*L(["Profit after tax", "Other comprehensive income", "Total result"], ["Laba setelah pajak", "Pendapatan komprehensif lain", "Total hasil"])],
               [("Jan–Sep 2025", [round(a[k]) for k in keys]), ("Jan–Sep 2026", [round(b[k]) for k in keys])], (0.5, 2.0, 8.4, 4.8), [MID, RED], "#,##0;\u2212#,##0", overlap=-5)
    comment(s, [
        L(f"Profit after tax rose from {bn(a.profit_after_tax_bn)} to {bn(b.profit_after_tax_bn)}.", f"Laba setelah pajak naik dari {bn(a.profit_after_tax_bn)} ke {bn(b.profit_after_tax_bn)}."),
        L(f"Other comprehensive income (gains and losses booked outside profit) went from {bn(a.oci_bn)} to {bn(b.oci_bn)}.", f"Pendapatan komprehensif lain (untung dan rugi yang dicatat di luar laba) berubah dari {bn(a.oci_bn)} ke {bn(b.oci_bn)}."),
        L(f"The total result fell to {bn(b.total_result_bn)}. Looking at profit alone would miss this.", f"Total hasil turun ke {bn(b.total_result_bn)}. Ini tidak terlihat kalau hanya melihat laba."),
        L("OJK does not break other comprehensive income down, so the cause is not visible here.", "OJK tidak merinci pendapatan komprehensif lain, jadi penyebabnya tidak terlihat di sini.")])

    # 7. checks
    o = oct_check.set_index(["segment", "account"]).difference
    s = slide(prs, L("What I checked before using the numbers", "Yang saya cek sebelum memakai angkanya"), L("Tables behind these checks are in the output folder of the repo.", "Tabel untuk pengecekan ini ada di folder output di repo."))
    rows = [L(["Check", "What I found", "What I did"], ["Cek", "Temuan", "Yang saya lakukan"]),
            [L("Outside total", "Total dari luar OJK"), L(f"OJK sharia plus conventional is within {pct(aaji.difference.abs().max(), 1)} of the totals AAJI reported for 2025 and Jan–Sep 2026", f"Syariah ditambah konvensional dari OJK selisih paling besar {pct(aaji.difference.abs().max(), 1)} dari total AAJI untuk 2025 dan Jan–Sep 2026"), L("Used the OJK figures", "Memakai angka OJK")],
            [L("October 2026", "Oktober 2026"), L(f"Conventional premiums {pct(o['Conventional', 'Pendapatan Premi'])}, claims {pct(o['Conventional', 'Klaim dan Manfaat Dibayar'])} and sharia contributions {pct(o['Sharia', CONTR])} against an average month. Everything drops at once, so some insurers have probably not reported yet", f"Dibanding rata-rata bulanan, premi konvensional {pct(o['Conventional', 'Pendapatan Premi'])}, klaim {pct(o['Conventional', 'Klaim dan Manfaat Dibayar'])}, dan kontribusi syariah {pct(o['Sharia', CONTR])}. Semuanya turun bersamaan, jadi kemungkinan ada perusahaan yang belum melapor"), L("Stopped at September 2026", "Berhenti di September 2026")],
            [L("Revisions", "Revisi"), L("The portal replaces some 2024 months in the older Excel files. The largest is October 2024, from Rp18.3 tn to Rp20.7 tn year to date", "Portal merevisi beberapa bulan 2024 dari file Excel lama. Yang terbesar Oktober 2024, dari Rp18,3 T ke Rp20,7 T (kumulatif sejak Januari)"), L("Used the portal for every month", "Memakai portal untuk semua bulan")],
            [L("September to November 2024", "September sampai November 2024"), L("Year to date contributions go up and then down again, also after the revision", "Kontribusi kumulatif naik lalu turun lagi, juga setelah direvisi"), L("Compared full years and Jan–Sep 2025 vs 2026, not single months of 2024", "Membandingkan setahun penuh dan Jan–Sep 2025 vs 2026, bukan per bulan di 2024")],
            [L("Account name", "Nama pos"), L("The contributions account was renamed in February 2026 and shows as two rows", "Nama pos kontribusi berubah di Februari 2026, sehingga muncul sebagai dua baris"), L("Joined into one series", "Digabung jadi satu")]]
    table(s, 0.6, 1.55, [2.3, 6.2, 3.6], rows, 0.78, size=11)

    # 8. questions
    s = slide(prs, L("What public data cannot answer yet", "Yang belum bisa dijawab dari data publik"), L("Industry totals only. No company data is used in this brief.", "Hanya angka total industri. Brief ini tidak memakai data perusahaan."))
    rows = [L(["Question", "Data needed", "Why it matters"], ["Pertanyaan", "Data yang dibutuhkan", "Kenapa penting"]),
            [L("What was sold in December 2024 and January 2025?", "Apa yang terjual di Desember 2024 dan Januari 2025?"), L("New contributions by product and channel, per month", "Kontribusi baru per produk dan kanal, per bulan"), L("Shows whether the drop is one large sale that did not repeat or a real slowdown", "Menunjukkan apakah penurunannya karena penjualan besar yang tidak terulang atau memang melambat")],
            [L("Why does sharia miss the recovery in conventional life?", "Kenapa syariah belum ikut pulih seperti konvensional?"), L("Sales by channel, sharia and conventional side by side", "Penjualan per kanal, syariah dan konvensional berdampingan"), L("Bank partners and agents may be selling a different mix", "Bank mitra dan agen mungkin menjual campuran produk yang berbeda")],
            [L("Are participants really staying longer?", "Apakah peserta memang bertahan lebih lama?"), L("Withdrawals by product and policy year", "Penarikan per produk dan tahun polis"), L("Separates better retention from a change in reporting", "Membedakan retensi yang membaik dari perubahan pelaporan")],
            [L("What drives other comprehensive income?", "Apa yang menggerakkan pendapatan komprehensif lain?"), L("Holdings by instrument and accounting class", "Kepemilikan per instrumen dan klasifikasi akuntansi"), L("It decides whether the year ends in profit or loss", "Menentukan apakah tahun ditutup untung atau rugi")]]
    table(s, 0.6, 1.6, [4.4, 3.7, 4.0], rows, 0.92)

    out = "brief.pptx" if lang == "en" else "brief.id.pptx"
    prs.save(out)
    print(out, "written,", len(prs.slides), "slides")


if __name__ == "__main__":
    build("en")
    build("id")
