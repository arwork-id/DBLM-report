import re
from io import BytesIO
import pandas as pd
import streamlit as st

st.set_page_config(page_title="DBLM Report Generator", layout="wide")

COLUMNS = [
    "Kode", "Nama Outlet", "Cabang Induk",
    "Tabungan NoA", "Tabungan NoA Saldo Nihil", "Tabungan Nominal",
    "Giro NoA", "Giro NoA Saldo Nihil", "Giro Nominal",
    "Deposito NoA", "Deposito NoA Saldo Nihil", "Deposito Nominal",
    "Total DPK NoA", "Total DPK Nominal",
    "Pembiayaan NoA", "Pembiayaan Nominal",
    "Laba/Rugi Nominal"
]

NUMERIC_COLUMNS = COLUMNS[3:]

DEFAULT_TARGETS = {
    "DPK": 5166.0,
    "Giro": 381.0,
    "Tabungan": 2224.0,
    "Deposito": 2561.0,
    "Pembiayaan": 1089.0,
    "Konsumer": 1089.0,
}

st.title("Aplikasi Filter Data & Laporan DBLM")
st.caption("Upload file DBLM, pilih cabang induk, lalu aplikasi menyusun laporan, ringkasan, dan tindak lanjut otomatis.")

def extract_report_date(title):
    if not isinstance(title, str):
        return ""
    match = re.search(r"(\d{1,2}-[A-Za-z]{3}-\d{4})", title)
    return match.group(1) if match else title.replace("Laporan DBLM", "").strip()

def normalize_branch_name(branch):
    branch = str(branch or "").strip()
    return branch

def short_branch_name(branch):
    text = normalize_branch_name(branch)
    text = text.replace("KANTOR CABANG ", "KC ")
    return text.title()

def read_dblm(uploaded_file, sheet_name):
    raw = pd.read_excel(uploaded_file, sheet_name=sheet_name, header=None, dtype=object)
    title = raw.iloc[0, 0] if raw.shape[0] else ""
    report_date = extract_report_date(title)
    data = raw.iloc[5:, 0:17].copy()
    data.columns = COLUMNS
    data = data.dropna(how="all")
    data = data[data["Cabang Induk"].notna()]
    data = data[~data["Kode"].astype(str).str.upper().str.contains("TOTAL KONSOLIDASI", na=False)]
    for col in NUMERIC_COLUMNS:
        data[col] = pd.to_numeric(data[col], errors="coerce").fillna(0)
    data["Kode"] = data["Kode"].astype(str).str.replace(r"\.0$", "", regex=True)
    return data.reset_index(drop=True), report_date

def make_summary(filtered):
    total = {
        "Tabungan": filtered["Tabungan Nominal"].sum(),
        "Giro": filtered["Giro Nominal"].sum(),
        "Deposito": filtered["Deposito Nominal"].sum(),
        "Total DPK": filtered["Total DPK Nominal"].sum(),
        "Total Pembiayaan": filtered["Pembiayaan Nominal"].sum(),
        "Total Laba/Rugi": filtered["Laba/Rugi Nominal"].sum(),
        "Total Outlet": len(filtered),
    }
    top_dpk = filtered.sort_values("Total DPK Nominal", ascending=False).head(1)
    top_pby = filtered.sort_values("Pembiayaan Nominal", ascending=False).head(1)
    total["Top DPK Outlet"] = top_dpk["Nama Outlet"].iloc[0] if len(top_dpk) else "-"
    total["Top DPK Nominal"] = top_dpk["Total DPK Nominal"].iloc[0] if len(top_dpk) else 0
    total["Top Pembiayaan Outlet"] = top_pby["Nama Outlet"].iloc[0] if len(top_pby) else "-"
    total["Top Pembiayaan Nominal"] = top_pby["Pembiayaan Nominal"].iloc[0] if len(top_pby) else 0
    return total

def tindak_lanjut(summary, targets):
    dpk_juta = summary["Total DPK"] / 1_000_000
    pby_juta = summary["Total Pembiayaan"] / 1_000_000
    laba = summary["Total Laba/Rugi"]
    notes = []
    if targets["DPK"] and dpk_juta < targets["DPK"]:
        notes.append("perkuat penghimpunan DPK melalui monitoring harian, aktivasi outlet berkontribusi rendah, dan dorong akuisisi dana murah")
    if targets["Pembiayaan"] and pby_juta < targets["Pembiayaan"]:
        notes.append("tindak lanjuti pipeline pembiayaan, percepat proses prospek layak, dan jaga kualitas akuisisi nasabah")
    if laba < 0:
        notes.append("evaluasi outlet dengan laba/rugi negatif dan susun tindakan perbaikan biaya atau produktivitas")
    if not notes:
        notes.append("pertahankan pencapaian dan lakukan pemantauan berkala terhadap DPK, pembiayaan, dan laba/rugi")
    return "Lakukan " + "; ".join(notes) + " secara terukur."

def build_excel(filtered, branch, report_date, targets):
    output = BytesIO()
    summary = make_summary(filtered)
    branch_display = short_branch_name(branch)
    title_date = report_date or "-"
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        wb = writer.book
        ws = wb.add_worksheet("Laporan DBLM")
        wp = wb.add_worksheet("Poin Penting")
        writer.sheets["Laporan DBLM"] = ws
        writer.sheets["Poin Penting"] = wp

        fmt_title = wb.add_format({"bold": True, "font_size": 14, "align": "center", "valign": "vcenter"})
        fmt_subtitle = wb.add_format({"bold": True, "font_size": 12, "align": "center", "valign": "vcenter"})
        fmt_group = wb.add_format({"bold": True, "align": "center", "valign": "vcenter", "border": 1, "bg_color": "#D9EAF7"})
        fmt_header = wb.add_format({"bold": True, "align": "center", "valign": "vcenter", "border": 1, "bg_color": "#EAF3F8", "text_wrap": True})
        fmt_cell = wb.add_format({"border": 1, "valign": "vcenter"})
        fmt_int = wb.add_format({"border": 1, "num_format": "#,##0", "align": "right"})
        fmt_money = wb.add_format({"border": 1, "num_format": "#,##0.00", "align": "right"})
        fmt_total = wb.add_format({"bold": True, "border": 1, "bg_color": "#FCE4D6", "num_format": "#,##0.00", "align": "right"})
        fmt_total_label = wb.add_format({"bold": True, "border": 1, "bg_color": "#FCE4D6", "align": "center"})
        fmt_section = wb.add_format({"bold": True, "font_size": 12, "bg_color": "#D9EAD3"})
        fmt_percent = wb.add_format({"border": 1, "num_format": "0.00%", "align": "right"})
        fmt_juta = wb.add_format({"border": 1, "num_format": "#,##0.00", "align": "right"})
        fmt_note = wb.add_format({"text_wrap": True, "valign": "top"})

        ws.merge_range("A1:Q1", f"LAPORAN DBLM {title_date}", fmt_title)
        ws.merge_range("A2:Q2", branch, fmt_subtitle)
        ws.merge_range("A3:C3", "CABANG", fmt_group)
        ws.merge_range("D3:F3", "TABUNGAN", fmt_group)
        ws.merge_range("G3:I3", "GIRO", fmt_group)
        ws.merge_range("J3:L3", "DEPOSITO", fmt_group)
        ws.merge_range("M3:N3", "TOTAL DPK", fmt_group)
        ws.merge_range("O3:P3", "PEMBIAYAAN", fmt_group)
        ws.write("Q3", "LABA / RUGI", fmt_group)

        headers = [
            "Kode", "Nama Outlet", "Cabang Induk", "NoA", "NoA Saldo Nihil", "Nominal",
            "NoA", "NoA Saldo Nihil", "Nominal", "NoA", "NoA Saldo Nihil", "Nominal",
            "NoA", "Nominal", "NoA", "Nominal", "Nominal"
        ]
        for c, h in enumerate(headers):
            ws.write(3, c, h, fmt_header)

        for r, (_, row) in enumerate(filtered.iterrows(), start=4):
            ws.write(r, 0, row["Kode"], fmt_cell)
            ws.write(r, 1, row["Nama Outlet"], fmt_cell)
            ws.write(r, 2, row["Cabang Induk"], fmt_cell)
            for idx, col in enumerate(COLUMNS[3:], start=3):
                fmt = fmt_int if "NoA" in col else fmt_money
                ws.write(r, idx, float(row[col]), fmt)

        total_row = 4 + len(filtered)
        ws.write(total_row, 0, "", fmt_total_label)
        ws.write(total_row, 1, "", fmt_total_label)
        ws.write(total_row, 2, "TOTAL KONSOLIDASI DBLM", fmt_total_label)
        for idx, col in enumerate(COLUMNS[3:], start=3):
            val = filtered[col].sum()
            fmt = fmt_int if "NoA" in col else fmt_total
            ws.write(total_row, idx, float(val), fmt)

        eval_start = total_row + 3
        ws.merge_range(eval_start, 0, eval_start, 5, "PT. BANK PEMBANGUNAN DAERAH", fmt_subtitle)
        ws.merge_range(eval_start + 1, 0, eval_start + 1, 5, "KALIMANTAN TIMUR DAN KALIMANTAN UTARA", fmt_subtitle)
        ws.merge_range(eval_start + 2, 0, eval_start + 2, 5, "LAPORAN EVALUASI PENCAPAIAN TARGET BISNIS DBLM", fmt_subtitle)
        ws.merge_range(eval_start + 3, 0, eval_start + 3, 5, branch, fmt_subtitle)
        eval_header_row = eval_start + 5
        eval_headers = ["Indikator", f"Realisasi {title_date.replace('-2026', '-26')}", "Pencapaian", "Target 30-Jun-26", "Deviasi %", "Deviasi Nominal"]
        for c, h in enumerate(eval_headers):
            ws.write(eval_header_row, c, h, fmt_header)

        indikator = [
            ("DPK", summary["Total DPK"] / 1_000_000, targets["DPK"]),
            ("Giro", summary["Giro"] / 1_000_000, targets["Giro"]),
            ("Tabungan", summary["Tabungan"] / 1_000_000, targets["Tabungan"]),
            ("Deposito", summary["Deposito"] / 1_000_000, targets["Deposito"]),
            ("Pembiayaan", summary["Total Pembiayaan"] / 1_000_000, targets["Pembiayaan"]),
            ("Konsumer", summary["Total Pembiayaan"] / 1_000_000, targets["Konsumer"]),
        ]
        for i, (name, realisasi, target) in enumerate(indikator, start=eval_header_row + 1):
            pencapaian = realisasi / target if target else 0
            ws.write(i, 0, name, fmt_cell)
            ws.write(i, 1, realisasi, fmt_juta)
            ws.write(i, 2, pencapaian, fmt_percent)
            ws.write(i, 3, target, fmt_juta)
            ws.write(i, 4, pencapaian - 1, fmt_percent)
            ws.write(i, 5, realisasi - target, fmt_juta)
        ws.write(eval_header_row + 7, 0, "(Dalam Jutaan Rupiah)", fmt_cell)

        widths = [12, 32, 28, 10, 16, 18, 10, 16, 18, 10, 16, 18, 10, 18, 10, 18, 18]
        for idx, width in enumerate(widths):
            ws.set_column(idx, idx, width)
        ws.freeze_panes(4, 0)

        wp.merge_range("A1:D1", "POIN PENTING LAPORAN DBLM", fmt_title)
        wp.merge_range("A2:D2", f"{branch} - {title_date}", fmt_subtitle)
        wp.write("A4", f"Ringkasan Data {branch_display}", fmt_section)
        ringkasan = [
            ("Total DPK", summary["Total DPK"]),
            ("Tabungan", summary["Tabungan"]),
            ("Giro", summary["Giro"]),
            ("Deposito", summary["Deposito"]),
            ("Total Pembiayaan", summary["Total Pembiayaan"]),
            ("Total Laba/Rugi", summary["Total Laba/Rugi"]),
        ]
        for r, (label, value) in enumerate(ringkasan, start=5):
            wp.write(r, 1, label, fmt_cell)
            wp.write(r, 2, value, fmt_money)

        wp.write("A13", "Komposisi DPK", fmt_section)
        wp.write_row("B14", ["Komponen", "Nominal", "Porsi terhadap Total DPK"], fmt_header)
        komposisi = [("Tabungan", summary["Tabungan"]), ("Giro", summary["Giro"]), ("Deposito", summary["Deposito"])]
        for r, (label, value) in enumerate(komposisi, start=14):
            wp.write(r, 1, label, fmt_cell)
            wp.write(r, 2, value, fmt_money)
            wp.write(r, 3, value / summary["Total DPK"] if summary["Total DPK"] else 0, fmt_percent)

        wp.write("A19", "Kontribusi Terbesar", fmt_section)
        wp.write(19, 1, "Unit/cabang kontribusi Total DPK terbesar", fmt_cell)
        wp.write(19, 2, summary["Top DPK Outlet"], fmt_cell)
        wp.write(19, 3, summary["Top DPK Nominal"], fmt_money)
        wp.write(20, 1, "Unit/cabang kontribusi Pembiayaan terbesar", fmt_cell)
        wp.write(20, 2, summary["Top Pembiayaan Outlet"], fmt_cell)
        wp.write(20, 3, summary["Top Pembiayaan Nominal"], fmt_money)

        wp.write("A23", "Tindak Lanjut Pencapaian Target", fmt_section)
        wp.merge_range("B24:D26", tindak_lanjut(summary, targets), fmt_note)
        wp.set_column("A:A", 4)
        wp.set_column("B:B", 48)
        wp.set_column("C:D", 24)
        wp.set_row(23, 54)

    output.seek(0)
    return output

uploaded = st.file_uploader("Upload file input DBLM (.xlsx)", type=["xlsx"])

if uploaded:
    xls = pd.ExcelFile(uploaded)
    sheet_name = st.selectbox("Pilih sheet data", xls.sheet_names, index=0)
    uploaded.seek(0)
    data, report_date = read_dblm(uploaded, sheet_name)
    branches = sorted(data["Cabang Induk"].dropna().unique().tolist())
    selected_branch = st.selectbox("Pilih Cabang Induk", branches, index=branches.index("KANTOR CABANG TENGGARONG") if "KANTOR CABANG TENGGARONG" in branches else 0)

    st.sidebar.header("Target Evaluasi")
    st.sidebar.caption("Nilai target dalam juta rupiah.")
    targets = {}
    for key, default in DEFAULT_TARGETS.items():
        targets[key] = st.sidebar.number_input(key, min_value=0.0, value=float(default), step=1.0)

    filtered = data[data["Cabang Induk"] == selected_branch].copy()
    summary = make_summary(filtered)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Outlet Terfilter", f"{summary['Total Outlet']:,}")
    c2.metric("Total DPK", f"Rp {summary['Total DPK']:,.0f}")
    c3.metric("Pembiayaan", f"Rp {summary['Total Pembiayaan']:,.0f}")
    c4.metric("Laba/Rugi", f"Rp {summary['Total Laba/Rugi']:,.0f}")

    st.subheader("Data Hasil Filter")
    st.dataframe(filtered, use_container_width=True)

    st.subheader("Poin Penting Otomatis")
    st.write(f"Total DPK: **Rp {summary['Total DPK']:,.0f}**")
    st.write(f"Komposisi DPK: Tabungan **{summary['Tabungan'] / summary['Total DPK']:.2%}**, Giro **{summary['Giro'] / summary['Total DPK']:.2%}**, Deposito **{summary['Deposito'] / summary['Total DPK']:.2%}**" if summary["Total DPK"] else "Komposisi DPK belum tersedia.")
    st.write(f"Kontribusi Total DPK terbesar: **{summary['Top DPK Outlet']}** sebesar **Rp {summary['Top DPK Nominal']:,.0f}**")
    st.write(f"Kontribusi Pembiayaan terbesar: **{summary['Top Pembiayaan Outlet']}** sebesar **Rp {summary['Top Pembiayaan Nominal']:,.0f}**")
    st.info(tindak_lanjut(summary, targets))

    report = build_excel(filtered, selected_branch, report_date, targets)
    safe_branch = selected_branch.replace(" ", "_").replace("/", "_")
    filename = f"Laporan_DBLM_{safe_branch}_{report_date or 'report'}.xlsx"
    st.download_button(
        "Download Laporan Excel",
        data=report,
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )
else:
    st.info("Silakan upload file input seperti 22042026_DBLM.xlsx.")
