"""Data statis update pelamar & submit resmi dari Instagram BKN (@bkngoidofficial)."""

import re
import sqlite3
from pathlib import Path
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

IG_BKN_UPDATED_AT = "01 Desember 2026 Pukul 09.49 WIB"
IG_BKN_TOTAL_PELAMAR = 297061
IG_BKN_TOTAL_SUBMIT = 65389

# Format: (Nama Instansi sesuai IG BKN, Jumlah Pelamar, Jumlah Submit)
IG_BKN_INSTANSI_STATS = [
    ("Kementerian Kehutanan", 54657, 13281),
    ("Kementerian Hukum", 46526, 14292),
    ("Kementerian Hak Asasi Manusia", 32669, 9430),
    ("Badan Pemeriksa Keuangan", 21658, 4308),
    ("Kementerian Koperasi", 21476, 6152),
    ("Badan Pengawasan Keuangan dan Pembangunan", 20251, 5623),
    ("Mahkamah Agung RI", 19783, 914),
    ("Badan Siber dan Sandi Negara", 14923, 1686),
    ("Kementerian Imigrasi dan Pemasyarakatan", 11804, 1231),
    ("Badan Gizi Nasional", 10779, 1515),
    ("Kementerian Kelautan dan Perikanan", 9284, 2426),
    ("Kementerian Pertanian", 9045, 1704),
    ("Kepolisian Negara", 6027, 495),
    ("Badan Pusat Statistik", 4991, 695),
    ("Kementerian Keuangan", 4538, 944),
    ("Kementerian Kesehatan", 2295, 194),
    ("Kementerian Agama", 2101, 291),
    ("Kejaksaan Republik Indonesia", 1761, 61),
    ("Kementerian Kependudukan Dan Pembangunan Keluarga/Badan Kependudukan Dan Keluarga Berencana Nasional", 1579, 139),
    ("Kementerian Pendidikan Dasar dan Menengah", 475, 4),
    ("Badan Intelijen Negara", 329, 4),
    ("Kementerian Luar Negeri", 110, 0),
]


def _load_db_kuota_map():
    db_path = Path(__file__).resolve().parent.parent / "data" / "pemantau.db"
    if not db_path.exists():
        return {}
    try:
        conn = sqlite3.connect(str(db_path))
        rows = conn.execute(
            "SELECT UPPER(TRIM(instansi)), SUM(jumlah) FROM formasi WHERE active=1 GROUP BY UPPER(TRIM(instansi))"
        ).fetchall()
        conn.close()
        return {r[0]: int(r[1] or 0) for r in rows if r[0]}
    except Exception:
        return {}


def _match_kuota(ig_name, kuota_map):
    key = ig_name.strip().upper()
    if key in kuota_map:
        return kuota_map[key]
    aliases = {
        "KEPOLISIAN NEGARA": "KEPOLISIAN NEGARA REPUBLIK INDONESIA",
        "KEMENTERIAN KEPENDUDUKAN DAN PEMBANGUNAN KELUARGA/BADAN KEPENDUDUKAN DAN KELUARGA BERENCANA NASIONAL": "KEMENTERIAN KEPENDUDUKAN DAN PEMBANGUNAN KELUARGA",
    }
    alt = aliases.get(key)
    if alt and alt in kuota_map:
        return kuota_map[alt]
    for db_inst, val in kuota_map.items():
        if key in db_inst or db_inst in key:
            return val
    return 0


def _find_dashboard_bottom_row(ws):
    bottom = ws.max_row
    for ch in getattr(ws, "_charts", []):
        anc = getattr(ch, "anchor", None)
        if isinstance(anc, str):
            m = re.search(r"(\d+)$", anc)
            if m:
                bottom = max(bottom, int(m.group(1)) + 18)
        elif anc is not None:
            to_obj = getattr(anc, "to", None)
            from_obj = getattr(anc, "_from", None)
            if to_obj is not None and hasattr(to_obj, "row"):
                bottom = max(bottom, int(to_obj.row) + 1)
            elif from_obj is not None and hasattr(from_obj, "row"):
                bottom = max(bottom, int(from_obj.row) + 19)
    return bottom


def _style_merged_range(ws, row, c1, c2, value=None, font=None, fill=None, border=None, alignment=None, num_format=None):
    if c2 > c1:
        ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
    for col_i in range(c1, c2 + 1):
        cell = ws.cell(row=row, column=col_i)
        if fill:
            cell.fill = fill
        if border:
            cell.border = border
    top_cell = ws.cell(row=row, column=c1)
    if value is not None:
        top_cell.value = value
    if font:
        top_cell.font = font
    if alignment:
        top_cell.alignment = alignment
    if num_format:
        top_cell.number_format = num_format
    return top_cell


def append_ig_bkn_to_dashboard(wb):
    if "Dashboard" not in wb.sheetnames:
        return
    ws = wb["Dashboard"]
    kuota_map = _load_db_kuota_map()

    thin = Side(border_style="thin", color="D1D5DB")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_navy = PatternFill("solid", fgColor="1E3A8A")
    fill_sub = PatternFill("solid", fgColor="EFF6FF")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_total = PatternFill("solid", fgColor="E2E8F0")

    font_banner = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_kpi_lbl = Font(name="Calibri", size=10, bold=True, color="1E3A8A")
    font_kpi_val = Font(name="Calibri", size=11, bold=True, color="0F172A")
    font_th = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_td = Font(name="Calibri", size=10, color="111827")
    font_tot = Font(name="Calibri", size=10, bold=True, color="0F172A")

    # Mulai tepat di bawah seluruh grafik Dashboard agar tidak bertumpuk
    start_row = _find_dashboard_bottom_row(ws) + 2

    # 1. Banner Judul Seksi IG BKN (sejajar B..P dengan tabel Dashboard di atasnya)
    ws.row_dimensions[start_row].height = 26
    _style_merged_range(
        ws,
        start_row,
        2,
        16,
        value=f"UPDATE PELAMAR NASIONAL RESMI IG BKN (@bkngoidofficial) — Data hingga {IG_BKN_UPDATED_AT}",
        font=font_banner,
        fill=fill_navy,
        alignment=Alignment(horizontal="left", vertical="center", indent=1),
    )

    # 2. Kartu Ringkasan Nasional (B..F, G..K, L..P)
    kpi_row = start_row + 1
    ws.row_dimensions[kpi_row].height = 24
    kpis = [
        (2, 6, f"Total Pelamar Nasional: {IG_BKN_TOTAL_PELAMAR:,}".replace(",", "."), font_kpi_val),
        (7, 11, f"Total Submit Nasional: {IG_BKN_TOTAL_SUBMIT:,}".replace(",", "."), font_kpi_val),
        (12, 16, f"Rasio Submit Nasional: {(IG_BKN_TOTAL_SUBMIT / IG_BKN_TOTAL_PELAMAR * 100):.1f}%".replace(".", ","), font_kpi_lbl),
    ]
    for c1, c2, text, fnt in kpis:
        _style_merged_range(
            ws,
            kpi_row,
            c1,
            c2,
            value=text,
            font=fnt,
            fill=fill_sub,
            border=border_cell,
            alignment=Alignment(horizontal="center", vertical="center"),
        )

    # 3. Header Tabel 22 Instansi (mengikuti grid B..P tanpa mengubah lebar kolom)
    # B: No | C..G: Instansi | H..I: Pelamar | J..K: Submit | L: % Submit | M..N: Kuota DB | O..P: Rasio Nasional
    th_row = start_row + 3
    ws.row_dimensions[th_row].height = 24
    col_specs = [
        (2, 2, "No.", "center"),
        (3, 7, "Instansi (Sumber: IG BKN)", "left"),
        (8, 9, "Pelamar", "center"),
        (10, 11, "Submit", "center"),
        (12, 12, "% Submit", "center"),
        (13, 14, "Kuota Instansi (DB)", "center"),
        (15, 16, "Rasio Nasional (1 : X)", "center"),
    ]
    for c1, c2, title, align_h in col_specs:
        _style_merged_range(
            ws,
            th_row,
            c1,
            c2,
            value=title,
            font=font_th,
            fill=fill_navy,
            border=border_cell,
            alignment=Alignment(horizontal=align_h, vertical="center", wrap_text=True),
        )

    # 4. Isi Baris 22 Instansi
    first_data_row = th_row + 1
    for i, (inst_name, pelamar, submit) in enumerate(IG_BKN_INSTANSI_STATS, start=1):
        r = first_data_row + i - 1
        ws.row_dimensions[r].height = 28 if len(inst_name) > 55 else 20
        row_fill = fill_zebra if i % 2 == 0 else None
        kuota_inst = _match_kuota(inst_name, kuota_map)

        _style_merged_range(
            ws, r, 2, 2, value=i, font=font_td, fill=row_fill, border=border_cell,
            alignment=Alignment(horizontal="center", vertical="center"),
        )
        _style_merged_range(
            ws, r, 3, 7, value=inst_name, font=font_td, fill=row_fill, border=border_cell,
            alignment=Alignment(horizontal="left", vertical="center", wrap_text=True),
        )
        _style_merged_range(
            ws, r, 8, 9, value=pelamar, font=font_td, fill=row_fill, border=border_cell,
            alignment=Alignment(horizontal="right", vertical="center"), num_format="#,##0",
        )
        _style_merged_range(
            ws, r, 10, 11, value=submit, font=font_td, fill=row_fill, border=border_cell,
            alignment=Alignment(horizontal="right", vertical="center"), num_format="#,##0",
        )
        _style_merged_range(
            ws, r, 12, 12, value=f"=IF(H{r}>0, J{r}/H{r}, 0)", font=font_td, fill=row_fill, border=border_cell,
            alignment=Alignment(horizontal="right", vertical="center"), num_format="0.0%",
        )
        _style_merged_range(
            ws, r, 13, 14,
            value=kuota_inst if kuota_inst > 0 else "-",
            font=font_td, fill=row_fill, border=border_cell,
            alignment=Alignment(horizontal="right" if kuota_inst > 0 else "center", vertical="center"),
            num_format="#,##0" if kuota_inst > 0 else None,
        )
        _style_merged_range(
            ws, r, 15, 16,
            value=f'=IF(ISNUMBER(M{r}), IF(M{r}>0, ROUND(H{r}/M{r}, 2), "-"), "-")',
            font=font_td, fill=row_fill, border=border_cell,
            alignment=Alignment(horizontal="center", vertical="center"), num_format="0.00",
        )

    # 5. Baris Total Bawah
    last_data_row = first_data_row + len(IG_BKN_INSTANSI_STATS) - 1
    tot_row = last_data_row + 1
    ws.row_dimensions[tot_row].height = 22

    _style_merged_range(ws, tot_row, 2, 2, value="", font=font_tot, fill=fill_total, border=border_cell)
    _style_merged_range(
        ws, tot_row, 3, 7, value="TOTAL (22 INSTANSI IG BKN)", font=font_tot, fill=fill_total, border=border_cell,
        alignment=Alignment(horizontal="left", vertical="center"),
    )
    _style_merged_range(
        ws, tot_row, 8, 9, value=f"=SUM(H{first_data_row}:H{last_data_row})", font=font_tot, fill=fill_total, border=border_cell,
        alignment=Alignment(horizontal="right", vertical="center"), num_format="#,##0",
    )
    _style_merged_range(
        ws, tot_row, 10, 11, value=f"=SUM(J{first_data_row}:J{last_data_row})", font=font_tot, fill=fill_total, border=border_cell,
        alignment=Alignment(horizontal="right", vertical="center"), num_format="#,##0",
    )
    _style_merged_range(
        ws, tot_row, 12, 12, value=f"=IF(H{tot_row}>0, J{tot_row}/H{tot_row}, 0)", font=font_tot, fill=fill_total, border=border_cell,
        alignment=Alignment(horizontal="right", vertical="center"), num_format="0.0%",
    )
    _style_merged_range(
        ws, tot_row, 13, 14, value=f"=SUM(M{first_data_row}:M{last_data_row})", font=font_tot, fill=fill_total, border=border_cell,
        alignment=Alignment(horizontal="right", vertical="center"), num_format="#,##0",
    )
    _style_merged_range(
        ws, tot_row, 15, 16, value=f'=IF(M{tot_row}>0, ROUND(H{tot_row}/M{tot_row}, 2), "-")', font=font_tot, fill=fill_total, border=border_cell,
        alignment=Alignment(horizontal="center", vertical="center"), num_format="0.00",
    )
