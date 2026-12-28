"""Data statis update pelamar resmi IG BKN & analisis rasio 3x kuota SKD ke SKB per formasi."""

from copy import copy
import re
import sqlite3
from pathlib import Path
from openpyxl.chart import Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

IG_BKN_UPDATED_AT = "27 Desember 2026 Pukul 08.30 WIB"

# Format: (Nama Instansi sesuai IG BKN, Jumlah Pelamar, Jumlah Submit)
IG_BKN_INSTANSI_STATS = [
    ("Kementerian Kesehatan", 88812, 79782),
    ("Kementerian Kehutanan", 611568, 541925),
    ("Kementerian Agama", 57526, 55290),
    ("Kejaksaan Republik Indonesia", 16230, 14631),
    ("Kementerian Pendidikan Tinggi, Sains, dan Teknologi", 174976, 163890),
    ("Mahkamah Agung RI", 119651, 102020),
    ("Kementerian Kependudukan Dan Pembangunan Keluarga/Badan Kependudukan Dan Keluarga Berencana Nasional", 44883, 40699),
    ("Badan Pusat Statistik", 347048, 327008),
    ("Kementerian Keuangan", 89534, 80801),
    ("Badan Intelijen Negara", 10614, 6320),
    ("Kementerian Imigrasi dan Pemasyarakatan", 494221, 439648),
    ("Kepolisian Negara", 26192, 21062),
    ("Kementerian Kelautan dan Perikanan", 114794, 106172),
    ("Kementerian Luar Negeri", 14974, 13118),
    ("Kementerian Pendidikan Dasar dan Menengah", 176069, 150828),
    ("Badan Pengawasan Keuangan dan Pembangunan", 157120, 143279),
    ("Badan Gizi Nasional", 156150, 138700),
    ("Kementerian Pertanian", 230939, 210810),
    ("Badan Pemeriksa Keuangan", 86218, 74765),
    ("Kementerian Koperasi", 115081, 103909),
    ("Badan Siber dan Sandi Negara", 28522, 14829),
    ("Kementerian Hak Asasi Manusia", 249817, 221104),
    ("Kementerian Hukum", 345298, 314580),
]

IG_BKN_TOTAL_PELAMAR = sum(x[1] for x in IG_BKN_INSTANSI_STATS)
IG_BKN_TOTAL_SUBMIT = sum(x[2] for x in IG_BKN_INSTANSI_STATS)


def _load_db_kuota_map():
    db_path = Path(__file__).resolve().parent.parent / "data" / "pemantau.db"
    if not db_path.exists():
        return {}
    try:
        conn = sqlite3.connect(str(db_path))
        cols = {r[1].lower() for r in conn.execute("PRAGMA table_info(formasi)").fetchall()}
        if "jenis_pengadaan" in cols:
            rows = conn.execute(
                "SELECT UPPER(TRIM(instansi)), SUM(jumlah) FROM formasi "
                "WHERE active=1 AND UPPER(COALESCE(jenis_pengadaan, 'CPNS'))='CPNS' "
                "GROUP BY UPPER(TRIM(instansi))"
            ).fetchall()
        else:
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
        "KEMENTERIAN PENDIDIKAN TINGGI, SAINS, DAN TEKNOLOGI": "KEMENTERIAN PENDIDIKAN TINGGI, SAINS DAN TEKNOLOGI",
        "KEMENTERIAN KEPENDUDUKAN DAN PEMBANGUNAN KELUARGA/BADAN KEPENDUDUKAN DAN KELUARGA BERENCANA NASIONAL": "KEMENTERIAN KEPENDUDUKAN DAN PEMBANGUNAN KELUARGA",
    }
    alt = aliases.get(key)
    if alt and alt in kuota_map:
        return kuota_map[alt]
    for db_inst, val in kuota_map.items():
        if len(key) >= 6 and len(db_inst) >= 6 and (key in db_inst or db_inst in key):
            print(f"  [WARN] Substring match kuota IG BKN: '{ig_name}' -> '{db_inst}' ({val})")
            return val
    print(f"  [WARN] Kuota DB tidak ditemukan untuk instansi IG BKN: '{ig_name}'")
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


def _badge_style_for_ratio(ratio_val):
    fill_green = PatternFill("solid", fgColor="DCFCE7")
    font_green = Font(name="Calibri", size=10, bold=True, color="166534")
    fill_amber = PatternFill("solid", fgColor="FEF3C7")
    font_amber = Font(name="Calibri", size=10, bold=True, color="92400E")
    fill_red = PatternFill("solid", fgColor="FEE2E2")
    font_red = Font(name="Calibri", size=10, bold=True, color="991B1B")
    if ratio_val is None or ratio_val <= 0:
        return None, Font(name="Calibri", size=10, color="6B7280")
    r_disp = round(ratio_val, 2)
    if r_disp < 10:
        return fill_green, font_green
    if r_disp <= 25:
        return fill_amber, font_amber
    return fill_red, font_red


def _count_prodi(pendidikan_val):
    if pendidikan_val is None:
        return None
    txt = str(pendidikan_val).strip()
    if not txt or txt == "-":
        return None
    if "SEMUA JURUSAN" in txt.upper():
        return "Semua"
    parts = [
        item.strip()
        for item in re.split(
            r"\s*\|\s*|\s+/\s+|[;\n]+|,\s*(?=(?:S-1|S-2|S-3|D-IV|D-III|D-II|D-I|SMK|SMA|SLTA|PROFESI|SPESIALIS))",
            txt,
            flags=re.IGNORECASE,
        )
        if item.strip()
    ]
    unique_parts = list(dict.fromkeys(item.upper() for item in parts))
    return max(1, len(unique_parts))


def _has_certificate_filter(cert_val):
    if cert_val is None:
        return False
    txt = str(cert_val).strip().upper()
    if not txt or txt in ("-", "TIDAK", "NO", "FALSE", "0", "NONE", "TIDAK ADA", "TIDAK WAJIB", "SERTIFIKAT AKREDITASI"):
        return False
    return True


def _is_quota_header(text_lower):
    if text_lower in ("kuota", "kebutuhan", "formasi", "alokasi", "jumlah", "jml"):
        return True
    if any(k in text_lower for k in ("kuota", "kebutuhan", "alokasi", "jml formasi", "jumlah formasi")):
        if "pelamar" not in text_lower and "tiket" not in text_lower:
            return True
    return False


def _append_skb_analysis_to_formasi_sheets(wb):
    """Tambahkan kolom Tiket SKB (3x), Jml Prodi, Rasio ke SKB, & Strategi SKD di semua sheet kementerian & Semua Formasi."""
    fill_green = PatternFill("solid", fgColor="DCFCE7")
    font_green = Font(name="Calibri", size=10, bold=True, color="166534")
    fill_amber = PatternFill("solid", fgColor="FEF3C7")
    font_amber = Font(name="Calibri", size=10, bold=True, color="92400E")
    fill_red = PatternFill("solid", fgColor="FEE2E2")
    font_red = Font(name="Calibri", size=10, bold=True, color="991B1B")

    updated_sheets = 0

    for sheet_name in wb.sheetnames:
        if sheet_name == "Dashboard":
            continue
        ws = wb[sheet_name]

        header_row = None
        last_col = 0
        col_kuota = None
        col_pelamar = None
        col_pendidikan = None
        col_sertifikat = None

        for r in range(1, min(15, ws.max_row + 1)):
            row_vals = {}
            for c in range(1, ws.max_column + 1):
                v = ws.cell(row=r, column=c).value
                if isinstance(v, str) and v.strip():
                    row_vals[c] = v.strip()
            low_map = {c: txt.lower() for c, txt in row_vals.items()}
            has_jabatan = any("jabatan" in t for t in low_map.values())
            quota_cols = [c for c, t in low_map.items() if _is_quota_header(t)]
            if has_jabatan and quota_cols:
                header_row = r
                last_col = max(row_vals.keys())
                col_kuota = quota_cols[0]
                for c, t in low_map.items():
                    if "jumlah pelamar" in t or t == "pelamar":
                        col_pelamar = c
                    elif "pendidikan" in t or "prodi" in t or "jurusan" in t:
                        col_pendidikan = c
                    elif "sertifikat" in t:
                        if col_sertifikat is None or "wajib" in t or "ada" in t:
                            col_sertifikat = c
                break

        if not header_row or not col_kuota:
            continue

        existing_headers = [
            str(ws.cell(row=header_row, column=c).value or "").strip()
            for c in range(1, last_col + 1)
        ]
        if "Tiket SKB (3x)" in existing_headers:
            continue

        c_tiket = last_col + 1
        c_prodi = last_col + 2
        c_rasio_skb = last_col + 3
        c_strategi = last_col + 4

        ref_th = ws.cell(row=header_row, column=last_col)
        new_headers = [
            (c_tiket, "Tiket SKB (3x)", 15),
            (c_prodi, "Jml Prodi", 12),
            (c_rasio_skb, "Rasio ke SKB (1 : X)", 19),
            (c_strategi, "Strategi & Peluang SKD", 31),
        ]
        for col_idx, title, width in new_headers:
            cell = ws.cell(row=header_row, column=col_idx, value=title)
            if ref_th.has_style:
                cell.font = copy(ref_th.font)
                cell.fill = copy(ref_th.fill)
                cell.border = copy(ref_th.border)
                cell.alignment = copy(ref_th.alignment)
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        kuota_let = get_column_letter(col_kuota)
        tiket_let = get_column_letter(c_tiket)
        prodi_let = get_column_letter(c_prodi)
        pelamar_let = get_column_letter(col_pelamar) if col_pelamar else None
        strategi_let = get_column_letter(c_strategi)

        first_data_r = None
        last_data_r = None

        for r in range(header_row + 1, ws.max_row + 1):
            row_texts = [
                str(ws.cell(row=r, column=c).value or "").strip().upper()
                for c in range(1, min(6, last_col + 1))
            ]
            is_total_row = any(t.startswith("TOTAL") for t in row_texts)
            k_val = ws.cell(row=r, column=col_kuota).value
            ref_td = ws.cell(row=r, column=last_col)

            if is_total_row and first_data_r and last_data_r:
                c1 = ws.cell(row=r, column=c_tiket, value=f"=SUM({tiket_let}{first_data_r}:{tiket_let}{last_data_r})")
                c2 = ws.cell(row=r, column=c_prodi, value="-")
                c3 = ws.cell(row=r, column=c_rasio_skb, value="-")
                c4 = ws.cell(row=r, column=c_strategi, value="-")
                for idx_c, cell in enumerate((c1, c2, c3, c4)):
                    if ref_td.has_style:
                        cell.font = copy(ref_td.font)
                        cell.fill = copy(ref_td.fill)
                        cell.border = copy(ref_td.border)
                    cell.alignment = Alignment(horizontal="right" if idx_c == 0 else "center", vertical="center")
                    if idx_c == 0:
                        cell.number_format = "#,##0"
                continue

            if not isinstance(k_val, (int, float)) or k_val <= 0:
                continue

            if first_data_r is None:
                first_data_r = r
            last_data_r = r

            prodi_cnt = _count_prodi(ws.cell(row=r, column=col_pendidikan).value) if col_pendidikan else None
            has_cert = _has_certificate_filter(ws.cell(row=r, column=col_sertifikat).value) if col_sertifikat else False

            c1 = ws.cell(row=r, column=c_tiket, value=f"={kuota_let}{r}*3")
            c2 = ws.cell(row=r, column=c_prodi, value=prodi_cnt if prodi_cnt is not None else "-")

            if pelamar_let:
                c3 = ws.cell(
                    row=r,
                    column=c_rasio_skb,
                    value=f'=IF(ISNUMBER({pelamar_let}{r}), ROUND({pelamar_let}{r}/{tiket_let}{r}, 2), "-")',
                )
            else:
                c3 = ws.cell(row=r, column=c_rasio_skb, value="-")

            ideal_lbl = "IDEAL (Est. 1-2 Prodi + Syarat Filter)" if has_cert else "POTENSIAL (Est. 1-2 Prodi)"
            pre_formula = (
                f'IF({kuota_let}{r}>=10, "WASPADA (Est. Pra-Data, Kuota >=10)", '
                f'IF(AND(ISNUMBER({prodi_let}{r}), {prodi_let}{r}<=2, {kuota_let}{r}<=2), "{ideal_lbl}", '
                f'IF(AND(ISNUMBER({prodi_let}{r}), {prodi_let}{r}<=3, {kuota_let}{r}>=3), "BAGUS (Est. Prodi Terbatas)", '
                f'IF(OR(NOT(ISNUMBER({prodi_let}{r})), {prodi_let}{r}>=5), '
                f'IF({kuota_let}{r}<=2, "KETAT (Est. Banyak Prodi)", "SEDANG (Est. Banyak Prodi)"), '
                f'"SEDANG (Est. 3-4 Prodi)"))))'
            )

            if pelamar_let:
                strat_formula = (
                    f'=IF(ISNUMBER({pelamar_let}{r}), '
                    f'IF({pelamar_let}{r}<={tiket_let}{r}, "AMAN (<= 3x Kuota)", '
                    f'IF(ROUND({pelamar_let}{r}/{kuota_let}{r}, 2)<10, "RENDAH (Peluang Tinggi)", '
                    f'IF(ROUND({pelamar_let}{r}/{kuota_let}{r}, 2)<=25, "SEDANG (Persaingan Normal)", "KETAT (Zona Perang)"))), '
                    f'{pre_formula})'
                )
            else:
                strat_formula = f"={pre_formula}"

            c4 = ws.cell(row=r, column=c_strategi, value=strat_formula)

            for cell in (c1, c2, c3, c4):
                if ref_td.has_style:
                    cell.font = copy(ref_td.font)
                    cell.fill = copy(ref_td.fill)
                    cell.border = copy(ref_td.border)

            c1.number_format = "#,##0"
            c1.alignment = Alignment(horizontal="right", vertical="center")
            c2.alignment = Alignment(horizontal="center", vertical="center")
            if isinstance(prodi_cnt, int):
                c2.number_format = "#,##0"
            c3.number_format = "0.00"
            c3.alignment = Alignment(horizontal="center", vertical="center")
            c4.alignment = Alignment(horizontal="center", vertical="center")

            is_many_prodi = (prodi_cnt == "Semua") or (isinstance(prodi_cnt, int) and prodi_cnt >= 5)
            if k_val >= 10:
                c4.fill = fill_amber
                c4.font = font_amber
            elif isinstance(prodi_cnt, int) and prodi_cnt <= 2 and k_val <= 2:
                c4.fill = fill_green
                c4.font = font_green
            elif isinstance(prodi_cnt, int) and prodi_cnt <= 3 and k_val >= 3:
                c4.fill = fill_green
                c4.font = font_green
            elif is_many_prodi and k_val <= 2:
                c4.fill = fill_red
                c4.font = font_red
            else:
                c4.fill = fill_amber
                c4.font = font_amber

        if first_data_r and last_data_r:
            rng = f"{strategi_let}{first_data_r}:{strategi_let}{last_data_r}"
            ws.conditional_formatting.add(
                rng,
                FormulaRule(
                    formula=[
                        f'OR(ISNUMBER(SEARCH("AMAN",{strategi_let}{first_data_r})),'
                        f'ISNUMBER(SEARCH("IDEAL",{strategi_let}{first_data_r})),'
                        f'ISNUMBER(SEARCH("POTENSIAL",{strategi_let}{first_data_r})),'
                        f'ISNUMBER(SEARCH("BAGUS",{strategi_let}{first_data_r})),'
                        f'ISNUMBER(SEARCH("RENDAH",{strategi_let}{first_data_r})))'
                    ],
                    fill=fill_green,
                    font=font_green,
                ),
            )
            ws.conditional_formatting.add(
                rng,
                FormulaRule(
                    formula=[
                        f'OR(ISNUMBER(SEARCH("SEDANG",{strategi_let}{first_data_r})),'
                        f'ISNUMBER(SEARCH("WASPADA",{strategi_let}{first_data_r})))'
                    ],
                    fill=fill_amber,
                    font=font_amber,
                ),
            )
            ws.conditional_formatting.add(
                rng,
                FormulaRule(
                    formula=[f'ISNUMBER(SEARCH("KETAT",{strategi_let}{first_data_r}))'],
                    fill=fill_red,
                    font=font_red,
                ),
            )

        if ws.auto_filter and ws.auto_filter.ref:
            m_af = re.match(r"^([A-Z]+)(\d+):([A-Z]+)(\d+)$", ws.auto_filter.ref)
            if m_af:
                ws.auto_filter.ref = f"{m_af.group(1)}{m_af.group(2)}:{strategi_let}{m_af.group(4)}"

        updated_sheets += 1

    print(f"  [OK] Kolom Tiket SKB (3x) & Strategi Prodi ditambahkan ke {updated_sheets} sheet formasi.")


def append_ig_bkn_to_dashboard(wb):
    if "Dashboard" in wb.sheetnames:
        ws = wb["Dashboard"]
        kuota_map = _load_db_kuota_map()

        thin = Side(border_style="thin", color="D1D5DB")
        sep_side = Side(border_style="medium", color="1E3A8A")
        border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
        border_sep_left = Border(left=sep_side, right=thin, top=thin, bottom=thin)

        fill_navy = PatternFill("solid", fgColor="1E3A8A")
        fill_navy_side = PatternFill("solid", fgColor="0F172A")
        fill_sub = PatternFill("solid", fgColor="EFF6FF")
        fill_sub_side = PatternFill("solid", fgColor="F1F5F9")
        fill_zebra = PatternFill("solid", fgColor="F8FAFC")
        fill_total = PatternFill("solid", fgColor="E2E8F0")

        font_banner = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        font_kpi_lbl = Font(name="Calibri", size=10, bold=True, color="1E3A8A")
        font_kpi_val = Font(name="Calibri", size=11, bold=True, color="0F172A")
        font_th = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        font_td = Font(name="Calibri", size=10, color="111827")
        font_tot = Font(name="Calibri", size=10, bold=True, color="0F172A")

        start_row = _find_dashboard_bottom_row(ws) + 2
        kpi_row = start_row + 1
        th_row = start_row + 3
        first_data_row = th_row + 1
        last_data_row = first_data_row + len(IG_BKN_INSTANSI_STATS) - 1
        tot_row = last_data_row + 1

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
        _style_merged_range(
            ws,
            start_row,
            17,
            20,
            value="ANALISIS KEKETATAN & TIKET SKB (3x KUOTA)",
            font=font_banner,
            fill=fill_navy_side,
            border=border_sep_left,
            alignment=Alignment(horizontal="center", vertical="center"),
        )
        _style_merged_range(
            ws,
            start_row,
            21,
            23,
            value="BASIS SUBMIT RIIL (SELESAI DAFTAR)",
            font=font_banner,
            fill=fill_navy,
            border=border_sep_left,
            alignment=Alignment(horizontal="center", vertical="center"),
        )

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

        _style_merged_range(
            ws,
            kpi_row,
            17,
            20,
            value=(
                f'="Rendah: "&COUNTIF(T{first_data_row}:T{last_data_row},"RENDAH")'
                f'&"  |  Sedang: "&COUNTIF(T{first_data_row}:T{last_data_row},"SEDANG")'
                f'&"  |  Ketat: "&COUNTIF(T{first_data_row}:T{last_data_row},"KETAT")'
            ),
            font=font_kpi_lbl,
            fill=fill_sub_side,
            border=border_sep_left,
            alignment=Alignment(horizontal="center", vertical="center"),
        )
        _style_merged_range(
            ws,
            kpi_row,
            21,
            23,
            value=(
                f'="Rendah: "&COUNTIF(W{first_data_row}:W{last_data_row},"RENDAH")'
                f'&"  |  Sedang: "&COUNTIF(W{first_data_row}:W{last_data_row},"SEDANG")'
                f'&"  |  Ketat: "&COUNTIF(W{first_data_row}:W{last_data_row},"KETAT")'
            ),
            font=font_kpi_lbl,
            fill=fill_sub,
            border=border_sep_left,
            alignment=Alignment(horizontal="center", vertical="center"),
        )

        ws.row_dimensions[th_row].height = 26
        left_headers = [
            (2, 2, "No.", "center"),
            (3, 7, "Instansi (Sumber: IG BKN)", "left"),
            (8, 9, "Pelamar", "center"),
            (10, 11, "Submit", "center"),
            (12, 12, "% Submit", "center"),
            (13, 14, "Kuota Instansi (DB)", "center"),
            (15, 16, "Rasio Kursi (1 : X)", "center"),
        ]
        for c1, c2, title, align_h in left_headers:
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

        right_headers = [
            (17, 18, "Tiket SKB (3x Kuota)", border_sep_left),
            (19, 19, "Rasio ke SKB (1 : X)", border_cell),
            (20, 20, "Status Keketatan", border_cell),
        ]
        for c1, c2, title, brd in right_headers:
            _style_merged_range(
                ws,
                th_row,
                c1,
                c2,
                value=title,
                font=font_th,
                fill=fill_navy_side,
                border=brd,
                alignment=Alignment(horizontal="center", vertical="center", wrap_text=True),
            )
        submit_headers = [
            (21, 21, "Rasio Submit (1 : X)", border_sep_left),
            (22, 22, "Rasio SKB Submit", border_cell),
            (23, 23, "Status (Submit)", border_cell),
        ]
        for c1, c2, title, brd in submit_headers:
            _style_merged_range(
                ws,
                th_row,
                c1,
                c2,
                value=title,
                font=font_th,
                fill=fill_navy,
                border=brd,
                alignment=Alignment(horizontal="center", vertical="center", wrap_text=True),
            )

        def _rasio_sort_key(item):
            inst, pel, _sub = item
            k = _match_kuota(inst, kuota_map)
            if k and k > 0:
                r = round(pel / k, 2)
                grup = 0 if r < 10 else (1 if r <= 25 else 2)
                return (grup, r, -k, pel)
            return (3, float('inf'), 0, pel)

        sorted_stats = sorted(IG_BKN_INSTANSI_STATS, key=_rasio_sort_key)
        for i, (inst_name, pelamar, submit) in enumerate(sorted_stats, start=1):
            r = first_data_row + i - 1
            ws.row_dimensions[r].height = 28 if len(inst_name) > 55 else 20
            row_fill = fill_zebra if i % 2 == 0 else None
            kuota_inst = _match_kuota(inst_name, kuota_map)
            ratio_est = (pelamar / kuota_inst) if kuota_inst > 0 else None
            badge_fill, badge_font = _badge_style_for_ratio(ratio_est)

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

            _style_merged_range(
                ws, r, 17, 18,
                value=f'=IF(ISNUMBER(M{r}), M{r}*3, "-")',
                font=font_td, fill=row_fill, border=border_sep_left,
                alignment=Alignment(horizontal="right" if kuota_inst > 0 else "center", vertical="center"),
                num_format="#,##0" if kuota_inst > 0 else None,
            )
            _style_merged_range(
                ws, r, 19, 19,
                value=f'=IF(ISNUMBER(Q{r}), IF(Q{r}>0, ROUND(H{r}/Q{r}, 2), "-"), "-")',
                font=font_td, fill=row_fill, border=border_cell,
                alignment=Alignment(horizontal="center", vertical="center"),
                num_format="0.00",
            )
            _style_merged_range(
                ws, r, 20, 20,
                value=f'=IF(O{r}="-", "-", IF(O{r}<10, "RENDAH", IF(O{r}<=25, "SEDANG", "KETAT")))',
                font=badge_font, fill=badge_fill or row_fill, border=border_cell,
                alignment=Alignment(horizontal="center", vertical="center"),
            )

            ratio_sub = (submit / kuota_inst) if kuota_inst > 0 else None
            sub_fill, sub_font = _badge_style_for_ratio(ratio_sub)
            _style_merged_range(
                ws, r, 21, 21,
                value=f'=IF(ISNUMBER(M{r}), IF(M{r}>0, ROUND(J{r}/M{r}, 2), "-"), "-")',
                font=font_td, fill=row_fill, border=border_sep_left,
                alignment=Alignment(horizontal="center", vertical="center"),
                num_format="0.00",
            )
            _style_merged_range(
                ws, r, 22, 22,
                value=f'=IF(ISNUMBER(Q{r}), IF(Q{r}>0, ROUND(J{r}/Q{r}, 2), "-"), "-")',
                font=font_td, fill=row_fill, border=border_cell,
                alignment=Alignment(horizontal="center", vertical="center"),
                num_format="0.00",
            )
            _style_merged_range(
                ws, r, 23, 23,
                value=f'=IF(U{r}="-", "-", IF(U{r}<10, "RENDAH", IF(U{r}<=25, "SEDANG", "KETAT")))',
                font=sub_font, fill=sub_fill or row_fill, border=border_cell,
                alignment=Alignment(horizontal="center", vertical="center"),
            )

        ws.row_dimensions[tot_row].height = 22
        _style_merged_range(ws, tot_row, 2, 2, value="", font=font_tot, fill=fill_total, border=border_cell)
        _style_merged_range(
            ws, tot_row, 3, 7, value=f"TOTAL ({len(IG_BKN_INSTANSI_STATS)} INSTANSI IG BKN)", font=font_tot, fill=fill_total, border=border_cell,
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
        _style_merged_range(
            ws, tot_row, 17, 18, value=f"=SUM(Q{first_data_row}:Q{last_data_row})", font=font_tot, fill=fill_total, border=border_sep_left,
            alignment=Alignment(horizontal="right", vertical="center"), num_format="#,##0",
        )
        _style_merged_range(
            ws, tot_row, 19, 19, value=f'=IF(Q{tot_row}>0, ROUND(H{tot_row}/Q{tot_row}, 2), "-")', font=font_tot, fill=fill_total, border=border_cell,
            alignment=Alignment(horizontal="center", vertical="center"), num_format="0.00",
        )
        _style_merged_range(
            ws, tot_row, 20, 20,
            value=f'=IF(O{tot_row}="-", "-", IF(O{tot_row}<10, "RENDAH", IF(O{tot_row}<=25, "SEDANG", "KETAT")))',
            font=font_tot, fill=fill_total, border=border_cell,
            alignment=Alignment(horizontal="center", vertical="center"),
        )
        _style_merged_range(
            ws, tot_row, 21, 21,
            value=f'=IF(M{tot_row}>0, ROUND(J{tot_row}/M{tot_row}, 2), "-")',
            font=font_tot, fill=fill_total, border=border_sep_left,
            alignment=Alignment(horizontal="center", vertical="center"),
            num_format="0.00",
        )
        _style_merged_range(
            ws, tot_row, 22, 22,
            value=f'=IF(Q{tot_row}>0, ROUND(J{tot_row}/Q{tot_row}, 2), "-")',
            font=font_tot, fill=fill_total, border=border_cell,
            alignment=Alignment(horizontal="center", vertical="center"),
            num_format="0.00",
        )
        _style_merged_range(
            ws, tot_row, 23, 23,
            value=f'=IF(U{tot_row}="-", "-", IF(U{tot_row}<10, "RENDAH", IF(U{tot_row}<=25, "SEDANG", "KETAT")))',
            font=font_tot, fill=fill_total, border=border_cell,
            alignment=Alignment(horizontal="center", vertical="center"),
        )

        side_widths = {"Q": 10, "R": 10, "S": 17, "T": 16, "U": 18, "V": 17, "W": 16}
        for col_let, w in side_widths.items():
            if (ws.column_dimensions[col_let].width or 0) < w:
                ws.column_dimensions[col_let].width = w

        cf_rules = [
            ("RENDAH", PatternFill("solid", fgColor="DCFCE7"), Font(name="Calibri", size=10, bold=True, color="166534")),
            ("SEDANG", PatternFill("solid", fgColor="FEF3C7"), Font(name="Calibri", size=10, bold=True, color="92400E")),
            ("KETAT", PatternFill("solid", fgColor="FEE2E2"), Font(name="Calibri", size=10, bold=True, color="991B1B")),
        ]
        for col_let in ("T", "W"):
            rng_s = f"{col_let}{first_data_row}:{col_let}{last_data_row}"
            for lbl, fl, fnt in cf_rules:
                ws.conditional_formatting.add(
                    rng_s,
                    FormulaRule(formula=[f'{col_let}{first_data_row}="{lbl}"'], fill=fl, font=fnt),
                )

        note_row = tot_row + 1
        ws.row_dimensions[note_row].height = 24
        _style_merged_range(
            ws,
            note_row,
            2,
            23,
            value=(
                "Definisi resmi IG BKN: Pelamar = jumlah memilih formasi (termasuk draft belum submit; urutan tabel & status Q:T memakai basis Pelamar/batas atas). "
                "Submit = jumlah menyelesaikan pendaftaran (status U:W memakai basis riil pra-verifikasi MS/TMS). Ambang rasio kursi: <10 RENDAH | 10-25 SEDANG | >25 KETAT."
            ),
            font=Font(name="Calibri", size=9, italic=True, color="334155"),
            fill=fill_sub_side,
            border=border_cell,
            alignment=Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1),
        )

    _append_skb_analysis_to_formasi_sheets(wb)
