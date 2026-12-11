#!/usr/bin/env python3
"""Mesin analitik lanjutan CPNS 2026:
1. Estimasi Persaingan Riil (Submit Instansi + Bobot Keterbukaan Prodi + Pangsa Kuota)
2. Time-Series Applicant Velocity & Proyeksi Penutupan IG BKN (SQLite ig_bkn_history)
3. Text-Mining Skor Filter Alami (0-100) & Kategori Benteng Syarat
4. Indeks ROI Formasi (0-100) & Arbitrase Regional (Pusat vs Daerah)
5. Exact Unit Matching Pelimpahan Kuota Pasal 40 PermenPANRB 18/2026
"""

import re
import sqlite3
import sys
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

DATA_START_ROW = 3
CLOSING_DATE = date(2026, 12, 21)

BULAN_ID = {
    "januari": 1,
    "februari": 2,
    "maret": 3,
    "april": 4,
    "mei": 5,
    "juni": 6,
    "juli": 7,
    "agustus": 8,
    "september": 9,
    "oktober": 10,
    "november": 11,
    "desember": 12,
}

# Snapshot historis resmi IG BKN (01 Desember 2026 Pukul 09.49 WIB)
DEC_01_SNAPSHOT = (
    "2026-12-01",
    "01 Desember 2026 Pukul 09.49 WIB",
    [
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
    ],
)

IG_NAME_TO_DB_UPPER = {
    "KEPOLISIAN NEGARA": "KEPOLISIAN NEGARA REPUBLIK INDONESIA",
    "KEMENTERIAN PENDIDIKAN TINGGI, SAINS, DAN TEKNOLOGI": "KEMENTERIAN PENDIDIKAN TINGGI, SAINS DAN TEKNOLOGI",
}


def _parse_id_date(label_text):
    m = re.search(r"(\d{1,2})\s+([A-Za-z]+)\s+(20\d{2})", label_text or "")
    if m:
        day = int(m.group(1))
        mon = BULAN_ID.get(m.group(2).lower(), 12)
        yr = int(m.group(3))
        try:
            return date(yr, mon, day)
        except ValueError:
            pass
    return date(2026, 12, 8)


def _norm_instansi_key(name):
    up = re.sub(r"\s+", " ", (name or "").strip().upper())
    return IG_NAME_TO_DB_UPPER.get(up, up)


def ensure_and_sync_ig_history(conn):
    """Simpan snapshot historis IG BKN di SQLite dan sinkronkan dengan ig_bkn_stats.py terbaru."""
    try:
        import ig_bkn_stats as ig
        curr_label = getattr(ig, "IG_BKN_UPDATED_AT", "08 Desember 2026 Pukul 09.30 WIB")
        curr_stats = list(getattr(ig, "IG_BKN_INSTANSI_STATS", []))
    except Exception:
        curr_label = "08 Desember 2026 Pukul 09.30 WIB"
        curr_stats = []

    curr_dt = _parse_id_date(curr_label)
    curr_iso = curr_dt.isoformat()

    history_by_date = defaultdict(dict)
    label_by_date = {}

    # Seed Dec 1 & current stats in memory
    for inst, pel, sub in DEC_01_SNAPSHOT[2]:
        history_by_date[DEC_01_SNAPSHOT[0]][inst] = (int(pel), int(sub))
    label_by_date[DEC_01_SNAPSHOT[0]] = DEC_01_SNAPSHOT[1]

    for inst, pel, sub in curr_stats:
        history_by_date[curr_iso][inst] = (int(pel), int(sub))
    label_by_date[curr_iso] = curr_label

    if conn is not None:
        try:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS ig_bkn_history (
                    snapshot_date TEXT NOT NULL,
                    updated_label TEXT NOT NULL,
                    instansi TEXT NOT NULL,
                    pelamar INTEGER NOT NULL,
                    submit INTEGER NOT NULL,
                    PRIMARY KEY (snapshot_date, instansi)
                )
                """
            )
            for snap_iso, snap_lbl, rows in (
                (DEC_01_SNAPSHOT[0], DEC_01_SNAPSHOT[1], DEC_01_SNAPSHOT[2]),
                (curr_iso, curr_label, curr_stats),
            ):
                for inst, pel, sub in rows:
                    conn.execute(
                        """
                        INSERT INTO ig_bkn_history (snapshot_date, updated_label, instansi, pelamar, submit)
                        VALUES (?, ?, ?, ?, ?)
                        ON CONFLICT(snapshot_date, instansi) DO UPDATE SET
                            updated_label = excluded.updated_label,
                            pelamar = excluded.pelamar,
                            submit = excluded.submit
                        """,
                        (snap_iso, snap_lbl, inst, int(pel), int(sub)),
                    )
            conn.commit()

            for r in conn.execute(
                "SELECT snapshot_date, updated_label, instansi, pelamar, submit FROM ig_bkn_history ORDER BY snapshot_date ASC"
            ).fetchall():
                s_date = r["snapshot_date"]
                history_by_date[s_date][r["instansi"]] = (int(r["pelamar"]), int(r["submit"]))
                label_by_date[s_date] = r["updated_label"]
        except sqlite3.OperationalError:
            pass

    return history_by_date, label_by_date, curr_iso


def load_db_instansi_aggregates(conn, pengadaan="CPNS"):
    """Hitung total kuota nasional & rata-rata jumlah prodi per instansi dari tabel formasi."""
    kuota_map = defaultdict(int)
    prodi_sum_map = defaultdict(int)
    paket_map = defaultdict(int)

    if conn is None:
        return kuota_map, {}

    sql = """
        SELECT instansi, COALESCE(jumlah, 0) AS jumlah, COALESCE(nama_pendidikan, '') AS nama_pendidikan
        FROM formasi
        WHERE active = 1 AND UPPER(COALESCE(jenis_pengadaan, 'CPNS')) = UPPER(?)
    """
    for r in conn.execute(sql, (pengadaan or "CPNS",)).fetchall():
        key = _norm_instansi_key(r["instansi"])
        kuota_map[key] += int(r["jumlah"] or 0)
        p_cnt = max(len([p for p in str(r["nama_pendidikan"]).split("|") if p.strip()]), 1)
        prodi_sum_map[key] += p_cnt
        paket_map[key] += 1

    avg_prodi_map = {
        k: (prodi_sum_map[k] / max(paket_map[k], 1)) for k in kuota_map
    }
    return kuota_map, avg_prodi_map


def build_velocity_records(conn, pengadaan="CPNS"):
    """Bangun analisis Applicant Velocity, Sleeping Giant, dan Proyeksi Penutupan 21 Des 2026."""
    history_by_date, label_by_date, latest_iso = ensure_and_sync_ig_history(conn)
    sorted_dates = sorted(history_by_date.keys())
    if not sorted_dates:
        return [], "", ""

    curr_iso = sorted_dates[-1]
    prev_iso = sorted_dates[0] if len(sorted_dates) == 1 else sorted_dates[-2]
    curr_dt = datetime.strptime(curr_iso, "%Y-%m-%d").date()
    prev_dt = datetime.strptime(prev_iso, "%Y-%m-%d").date()
    elapsed_days = max((curr_dt - prev_dt).days, 1)
    rem_days = max((CLOSING_DATE - curr_dt).days, 0)

    kuota_map, _ = load_db_instansi_aggregates(conn, pengadaan)
    curr_snap = history_by_date[curr_iso]
    prev_snap = history_by_date[prev_iso]

    records = []
    for inst_name, (pel_curr, sub_curr) in curr_snap.items():
        pel_prev, sub_prev = prev_snap.get(inst_name, (0, 0))
        d_pel = pel_curr - pel_prev
        d_sub = sub_curr - sub_prev
        vel_pel = d_pel / elapsed_days if inst_name in prev_snap else (pel_curr / elapsed_days)
        vel_sub = d_sub / elapsed_days if inst_name in prev_snap else (sub_curr / elapsed_days)

        pct_sub = (sub_curr / pel_curr) if pel_curr > 0 else 0.0
        draft_cnt = max(pel_curr - sub_curr, 0)
        db_key = _norm_instansi_key(inst_name)
        kuota_db = kuota_map.get(db_key, 0)

        rasio_kursi_now = (pel_curr / kuota_db) if kuota_db > 0 else 0.0
        rasio_submit_now = (sub_curr / kuota_db) if kuota_db > 0 else 0.0

        proj_pel = int(round(pel_curr + max(vel_pel, 0.0) * rem_days))
        proj_rasio = (proj_pel / kuota_db) if kuota_db > 0 else 0.0

        if pct_sub < 0.20 and pel_curr >= 3000:
            sg_status = "SLEEPING GIANT (Draft >80%)"
        elif pct_sub < 0.35:
            sg_status = "WASPADA LONJAKAN"
        else:
            sg_status = "STABIL / MATANG"

        records.append({
            "instansi": inst_name,
            "db_key": db_key,
            "pel_prev": pel_prev,
            "pel_curr": pel_curr,
            "sub_curr": sub_curr,
            "draft_cnt": draft_cnt,
            "pct_sub": pct_sub,
            "delta_pel": d_pel if inst_name in prev_snap else pel_curr,
            "vel_pel": vel_pel,
            "vel_sub": vel_sub,
            "kuota_db": kuota_db,
            "rasio_kursi_now": rasio_kursi_now,
            "rasio_submit_now": rasio_submit_now,
            "proj_pel": proj_pel,
            "proj_rasio": proj_rasio,
            "sg_status": sg_status,
            "elapsed_days": elapsed_days,
            "rem_days": rem_days,
        })

    records.sort(key=lambda x: (-x["pel_curr"], x["instansi"]))
    return records, label_by_date.get(prev_iso, prev_iso), label_by_date.get(curr_iso, curr_iso)


def compute_filter_alami_100(item, helpers):
    """Hitung Skor Filter Alami (0-100) + Kategori Benteng Syarat."""
    syarat_json = item.get("syarat_json")
    jobdesc = item.get("jobdesc") or ""
    butuh_str_int = int(item.get("butuh_str") or 0)
    has_toefl, has_cert, has_akred = helpers["classify_syarat_flags"](syarat_json, butuh_str_int)
    kw_lower = helpers["extract_syarat_keywords"](syarat_json, butuh_str_int).lower()
    ipk_str = helpers["extract_ipk_minimal"](syarat_json, jobdesc)

    score = 0
    if has_toefl:
        score += 35

    if has_akred:
        if "unggul" in kw_lower or "(a)" in kw_lower:
            score += 25
        else:
            score += 15

    max_ipk = 0.0
    for part in ipk_str.split("/"):
        p_clean = part.strip().replace(",", ".")
        try:
            max_ipk = max(max_ipk, float(p_clean))
        except ValueError:
            pass
    if max_ipk >= 3.25:
        score += 20
    elif max_ipk >= 3.00:
        score += 10

    if has_cert:
        score += 15

    usia_max = item.get("usia_max")
    if (usia_max is not None and int(usia_max) < 35) or ("buta warna" in kw_lower) or ("tinggi badan" in kw_lower):
        score += 5

    score = min(score, 100)
    if score >= 60:
        cat = "BENTENG TINGGI"
    elif score >= 30:
        cat = "FILTER SEDANG"
    else:
        cat = "TERBUKA UMUM"
    return score, cat


def compute_exact_unit_limpahan_map(conn, pengadaan, global_ranked):
    """Pencocokan langsung Pasal 40 pada unit lokasi, jabatan, dan kualifikasi pendidikan yang persis sama."""
    if conn is None or not global_ranked:
        return {}, []

    target_keys = set()
    for it in global_ranked:
        inst = (it.get("instansi") or "").strip()
        jab = (it.get("nama_jabatan") or "").strip()
        lok = (it.get("lokasi") or "").strip()
        pend = (it.get("nama_pendidikan") or "").strip()
        if inst and jab:
            target_keys.add((inst, jab, lok, pend))

    sql = """
        SELECT
            instansi,
            nama_jabatan,
            COALESCE(lokasi, '') AS lokasi,
            COALESCE(nama_pendidikan, '') AS nama_pendidikan,
            UPPER(COALESCE(jenis_formasi, 'UMUM')) AS jenis_formasi,
            SUM(COALESCE(jumlah, 0)) AS total_kuota
        FROM formasi
        WHERE active = 1 AND UPPER(COALESCE(jenis_pengadaan, 'CPNS')) = UPPER(?)
        GROUP BY instansi, nama_jabatan, COALESCE(lokasi, ''), COALESCE(nama_pendidikan, ''), UPPER(COALESCE(jenis_formasi, 'UMUM'))
    """
    grouped = defaultdict(lambda: {"umum": 0, "cumlaude": 0, "disabilitas": 0, "lainnya": 0})
    for r in conn.execute(sql, (pengadaan or "CPNS",)).fetchall():
        key = (
            (r["instansi"] or "").strip(),
            (r["nama_jabatan"] or "").strip(),
            (r["lokasi"] or "").strip(),
            (r["nama_pendidikan"] or "").strip(),
        )
        if key not in target_keys:
            continue
        jf = r["jenis_formasi"]
        q = int(r["total_kuota"] or 0)
        if "UMUM" in jf:
            grouped[key]["umum"] += q
        elif "LULUSAN TERBAIK" in jf or "CUMLAUDE" in jf:
            grouped[key]["cumlaude"] += q
        elif "DISABILITAS" in jf:
            grouped[key]["disabilitas"] += q
        else:
            grouped[key]["lainnya"] += q

    limpahan_label_map = {}
    opt_rows = []
    for key, cnts in grouped.items():
        khusus_tot = cnts["cumlaude"] + cnts["disabilitas"] + cnts["lainnya"]
        tot_all = cnts["umum"] + khusus_tot
        if tot_all <= 0:
            continue
        if cnts["umum"] > 0 and khusus_tot > 0:
            limpahan_label_map[key] = f"+{khusus_tot} Kursi Khusus"
        else:
            limpahan_label_map[key] = "-"

        opt_rows.append({
            "instansi": key[0],
            "jabatan": key[1],
            "lokasi": key[2] or "-",
            "pendidikan": key[3] or "-",
            "umum": cnts["umum"],
            "cumlaude": cnts["cumlaude"],
            "disabilitas": cnts["disabilitas"],
            "lainnya": cnts["lainnya"],
            "total": tot_all,
            "khusus": khusus_tot,
        })

    opt_rows.sort(key=lambda x: (-x["khusus"], -x["total"], x["instansi"], x["jabatan"], x["lokasi"]))
    return limpahan_label_map, opt_rows


def build_optimalisasi_section_exact(dash_ws, opt_rows):
    """Tulis Section 6 di Dashboard berdasarkan Exact Unit Matching Pasal 40."""
    if not opt_rows:
        return

    display_rows = opt_rows[:25]
    start_title_r = dash_ws.max_row + 2
    hdr_r = start_title_r + 1
    data_start_r = hdr_r + 1

    sec_font = Font(name="Calibri", size=11, bold=True, color="1B365D")
    tbl_hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(fill_type="solid", fgColor="F8FAFC")
    white_fill = PatternFill(fill_type="solid", fgColor="FFFFFF")
    thin_border = Border(
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
    )

    dash_ws.row_dimensions[start_title_r].height = 24
    t_cell = dash_ws.cell(
        row=start_title_r,
        column=2,
        value="6. PETA POTENSI OPTIMALISASI FORMASI — EXACT UNIT MATCHING (PASAL 40 PERMENPANRB 18/2026)",
    )
    t_cell.font = sec_font

    dash_ws.row_dimensions[hdr_r].height = 28
    for c1_m, c2_m in ((4, 5), (6, 9), (15, 16)):
        dash_ws.merge_cells(start_row=hdr_r, start_column=c1_m, end_row=hdr_r, end_column=c2_m)

    headers = [
        (2, "No."),
        (3, "Instansi"),
        (4, "Nama Jabatan"),
        (6, "Unit Penempatan & Pendidikan"),
        (10, "Umum"),
        (11, "Cum Laude"),
        (12, "Disabilitas"),
        (13, "Khusus Lain"),
        (14, "Total Unit"),
        (15, "Status Pelimpahan Unit"),
    ]
    for col_i, h_txt in headers:
        c = dash_ws.cell(row=hdr_r, column=col_i, value=h_txt)
        c.font = tbl_hdr_font
        c.alignment = Alignment(
            horizontal="center" if col_i in (2, 10, 11, 12, 13, 14, 15) else "left",
            vertical="center",
            wrap_text=True,
        )
    for col_i in range(2, 17):
        c = dash_ws.cell(row=hdr_r, column=col_i)
        c.fill = PatternFill(fill_type="solid", fgColor="0F766E")
        c.border = thin_border

    for idx, orow in enumerate(display_rows, start=1):
        r = data_start_r + idx - 1
        r_fill = zebra_fill if idx % 2 == 0 else white_fill
        dash_ws.row_dimensions[r].height = 30
        for c1_m, c2_m in ((4, 5), (6, 9), (15, 16)):
            dash_ws.merge_cells(start_row=r, start_column=c1_m, end_row=r, end_column=c2_m)

        has_limpahan = orow["umum"] > 0 and orow["khusus"] > 0
        status_txt = (
            f"+{orow['khusus']} Kursi Khusus (Limpahan)"
            if has_limpahan
            else ("Khusus Saja" if orow["umum"] == 0 else "Murni Formasi Umum")
        )
        unit_desc = f"{orow['lokasi']}  |  [{orow['pendidikan']}]"

        dash_ws.cell(row=r, column=2, value=idx).number_format = "#,##0"
        dash_ws.cell(row=r, column=3, value=orow["instansi"])
        dash_ws.cell(row=r, column=4, value=orow["jabatan"])
        dash_ws.cell(row=r, column=6, value=unit_desc)
        dash_ws.cell(row=r, column=10, value=orow["umum"]).number_format = "#,##0"
        dash_ws.cell(row=r, column=11, value=orow["cumlaude"]).number_format = "#,##0"
        dash_ws.cell(row=r, column=12, value=orow["disabilitas"]).number_format = "#,##0"
        dash_ws.cell(row=r, column=13, value=orow["lainnya"]).number_format = "#,##0"
        dash_ws.cell(row=r, column=14, value=orow["total"]).number_format = "#,##0"
        dash_ws.cell(row=r, column=15, value=status_txt)

        for col_i in range(2, 17):
            cell = dash_ws.cell(row=r, column=col_i)
            cell.fill = r_fill
            cell.border = thin_border
            if col_i == 15:
                cell.font = Font(
                    name="Calibri",
                    size=10,
                    bold=True,
                    color="15803D" if has_limpahan else "64748B",
                )
                if has_limpahan:
                    cell.fill = PatternFill(fill_type="solid", fgColor="DCFCE7")
            elif col_i in (3, 14):
                cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            else:
                cell.font = Font(name="Calibri", size=10, color="1E293B")

            if col_i in (2, 10, 11, 12, 13, 14, 15):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)


def build_analisis_strategis_sheet(wb, global_ranked, velocity_records, prev_lbl, curr_lbl, scrape_display, add_nav_fn):
    """Bangun sheet khusus 'Analisis Strategis': Top 20 ROI, Arbitrase Pusat vs Daerah, dan Applicant Velocity."""
    if "Analisis Strategis" in wb.sheetnames:
        del wb["Analisis Strategis"]
    insert_idx = 3 if "Simulasi Pilihan" in wb.sheetnames else 2
    ws = wb.create_sheet(title="Analisis Strategis", index=insert_idx)
    ws.views.sheetView[0].showGridLines = True

    add_nav_fn(
        ws,
        13,
        f"ANALISIS STRATEGIS: HIDDEN GEM (ROI), ARBITRASE PUSAT VS DAERAH & VELOCITY PELAMAR BKN  |  Scrape: {scrape_display}",
    )

    col_widths = {
        "A": 3,
        "B": 6,
        "C": 28,
        "D": 26,
        "E": 14,
        "F": 15,
        "G": 14,
        "H": 14,
        "I": 16,
        "J": 16,
        "K": 16,
        "L": 18,
        "M": 32,
    }
    for col_l, w in col_widths.items():
        ws.column_dimensions[col_l].width = w

    sec_font = Font(name="Calibri", size=11, bold=True, color="1B365D")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(fill_type="solid", fgColor="F8FAFC")
    white_fill = PatternFill(fill_type="solid", fgColor="FFFFFF")
    thin_border = Border(
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
    )

    # --- TABEL 1: TOP 20 HIDDEN GEM (INDEKS ROI FORMASI TERTINGGI) ---
    ws.row_dimensions[2].height = 8
    ws.row_dimensions[3].height = 24
    t1 = ws.cell(row=3, column=2, value="1. TOP 20 FORMASI 'HIDDEN GEM' BERDASARKAN INDEKS ROI (GAJI × PELUANG SKD × FILTER ALAMI)")
    t1.font = sec_font

    ws.row_dimensions[4].height = 28
    roi_headers = [
        (2, "Rank"),
        (3, "Instansi"),
        (4, "Nama Jabatan"),
        (5, "Penempatan"),
        (6, "Kuota"),
        (7, "Tiket SKB (3x)"),
        (8, "Jml Prodi"),
        (9, "Est. Rasio SKB Riil"),
        (10, "Gaji Tengah"),
        (11, "Skor Filter Alami"),
        (12, "Indeks ROI (0-100)"),
        (13, "Lokasi Penempatan"),
    ]
    for col_i, h_txt in roi_headers:
        c = ws.cell(row=4, column=col_i, value=h_txt)
        c.font = hdr_font
        c.fill = PatternFill(fill_type="solid", fgColor="1B365D")
        c.border = thin_border
        c.alignment = Alignment(horizontal="center" if col_i in (2, 5, 6, 7, 8, 9, 10, 11, 12) else "left", vertical="center", wrap_text=True)

    top_roi_items = sorted(
        global_ranked,
        key=lambda x: (-float(x.get("_roi_score", 0.0)), -int(x.get("gaji_max") or 0), x.get("instansi") or ""),
    )[:20]

    for idx, it in enumerate(top_roi_items, start=1):
        r = 4 + idx
        r_fill = zebra_fill if idx % 2 == 0 else white_fill
        ws.row_dimensions[r].height = 26

        c_rank = ws.cell(row=r, column=2, value=idx)
        c_inst = ws.cell(row=r, column=3, value=it.get("instansi") or "-")
        if it.get("_sheet_name") and it.get("_sheet_row"):
            c_inst.hyperlink = f"#'{it['_sheet_name']}'!A{it['_sheet_row']}"
        c_jab = ws.cell(row=r, column=4, value=it.get("nama_jabatan") or "-")
        c_pen = ws.cell(row=r, column=5, value=it.get("_tipe_penempatan") or "-")
        c_kuota = ws.cell(row=r, column=6, value=int(it.get("jumlah") or 0))
        c_tiket = ws.cell(row=r, column=7, value=int(it.get("jumlah") or 0) * 3)
        c_prodi = ws.cell(row=r, column=8, value=int(it.get("_jml_prodi") or 1))
        est_rasio = it.get("_est_rasio_skb_riil")
        c_rasio = ws.cell(row=r, column=9, value=f"1 : {est_rasio:,.2f}".replace(".", ",") if est_rasio is not None else "-")
        c_gaji = ws.cell(row=r, column=10, value=int(it.get("_gaji_tengah") or 0))
        c_flt = ws.cell(row=r, column=11, value=int(it.get("_filter_score_100") or 0))
        c_roi = ws.cell(row=r, column=12, value=round(float(it.get("_roi_score") or 0.0), 1))
        c_lok = ws.cell(row=r, column=13, value=it.get("lokasi") or "-")

        c_rank.number_format = "#,##0"
        c_kuota.number_format = '#,##0" org"'
        c_tiket.number_format = "#,##0"
        c_prodi.number_format = '#,##0" prodi"'
        c_gaji.number_format = '"Rp "#,##0'
        c_flt.number_format = '0" / 100"'
        c_roi.number_format = "0.0"

        for col_i in range(2, 14):
            cell = ws.cell(row=r, column=col_i)
            cell.fill = r_fill
            cell.border = thin_border
            if col_i == 3:
                cell.font = Font(name="Calibri", size=10, bold=True, underline="single", color="1D4ED8")
            elif col_i == 12:
                cell.font = Font(name="Calibri", size=11, bold=True, color="5B21B6")
                cell.fill = PatternFill(fill_type="solid", fgColor="EDE9FE")
            elif col_i in (6, 7, 10):
                cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            else:
                cell.font = Font(name="Calibri", size=10, color="1E293B")
            cell.alignment = Alignment(
                horizontal="center" if col_i in (2, 5, 6, 7, 8, 9, 10, 11, 12) else "left",
                vertical="center",
                wrap_text=True,
            )

    # --- TABEL 2: ARBITRASE REGIONAL (PUSAT VS DAERAH PER NAMA JABATAN) ---
    arb_title_r = 4 + len(top_roi_items) + 2
    arb_hdr_r = arb_title_r + 1
    ws.row_dimensions[arb_title_r].height = 24
    t2 = ws.cell(row=arb_title_r, column=2, value="2. ARBITRASE REGIONAL: PERBANDINGAN PENEMPATAN PUSAT (JAKARTA) VS DAERAH PER JABATAN")
    t2.font = sec_font

    ws.row_dimensions[arb_hdr_r].height = 28
    arb_headers = [
        (2, "No."),
        (3, "Nama Jabatan"),
        (4, "Kuota Pusat"),
        (5, "Kuota Daerah"),
        (6, "Kuota Jatim"),
        (7, "Gaji Tengah Pusat"),
        (8, "Gaji Tengah Daerah"),
        (9, "Selisih Gaji"),
        (10, "Avg Prodi Pusat"),
        (11, "Avg Prodi Daerah"),
        (12, "Avg ROI Daerah"),
        (13, "Rekomendasi Strategi"),
    ]
    for col_i, h_txt in arb_headers:
        c = ws.cell(row=arb_hdr_r, column=col_i, value=h_txt)
        c.font = hdr_font
        c.fill = PatternFill(fill_type="solid", fgColor="0F766E")
        c.border = thin_border
        c.alignment = Alignment(horizontal="center" if col_i not in (3, 13) else "left", vertical="center", wrap_text=True)

    jab_arb = defaultdict(lambda: {
        "k_pusat": 0, "k_daerah": 0, "k_jatim": 0,
        "g_pusat": [], "g_daerah": [],
        "p_pusat": [], "p_daerah": [],
        "roi_pusat": [], "roi_daerah": [],
    })
    for it in global_ranked:
        jname = (it.get("nama_jabatan") or "Tanpa Jabatan").strip()
        k = int(it.get("jumlah") or 0)
        gt = int(it.get("_gaji_tengah") or 0)
        jp = int(it.get("_jml_prodi") or 1)
        roi = float(it.get("_roi_score") or 0.0)
        if it.get("_tipe_penempatan") == "Pusat":
            jab_arb[jname]["k_pusat"] += k
            if gt > 0:
                jab_arb[jname]["g_pusat"].append(gt)
            jab_arb[jname]["p_pusat"].append(jp)
            jab_arb[jname]["roi_pusat"].append(roi)
        else:
            jab_arb[jname]["k_daerah"] += k
            if it.get("_is_jatim"):
                jab_arb[jname]["k_jatim"] += k
            if gt > 0:
                jab_arb[jname]["g_daerah"].append(gt)
            jab_arb[jname]["p_daerah"].append(jp)
            jab_arb[jname]["roi_daerah"].append(roi)

    sorted_arb = sorted(
        jab_arb.items(),
        key=lambda kv: (-(kv[1]["k_pusat"] + kv[1]["k_daerah"]), kv[0]),
    )
    for idx, (jname, st) in enumerate(sorted_arb, start=1):
        r = arb_hdr_r + idx
        r_fill = zebra_fill if idx % 2 == 0 else white_fill
        ws.row_dimensions[r].height = 26

        avg_gp = int(round(sum(st["g_pusat"]) / len(st["g_pusat"]))) if st["g_pusat"] else 0
        avg_gd = int(round(sum(st["g_daerah"]) / len(st["g_daerah"]))) if st["g_daerah"] else 0
        diff_g = (avg_gd - avg_gp) if (avg_gp > 0 and avg_gd > 0) else 0
        avg_pp = round(sum(st["p_pusat"]) / len(st["p_pusat"]), 1) if st["p_pusat"] else 0.0
        avg_pd = round(sum(st["p_daerah"]) / len(st["p_daerah"]), 1) if st["p_daerah"] else 0.0
        avg_roid = round(sum(st["roi_daerah"]) / len(st["roi_daerah"]), 1) if st["roi_daerah"] else 0.0
        avg_roip = round(sum(st["roi_pusat"]) / len(st["roi_pusat"]), 1) if st["roi_pusat"] else 0.0

        if st["k_daerah"] == 0:
            rekom = "HANYA TERSEDIA DI PUSAT"
        elif st["k_pusat"] == 0:
            rekom = "HANYA TERSEDIA DI DAERAH"
        elif avg_roid >= avg_roip + 3.0:
            rekom = "ARBITRASE DAERAH (Peluang Lebih Longgar)"
        elif avg_gp > avg_gd + 1500000:
            rekom = "UNGGUL GAJI DI PUSAT"
        else:
            rekom = "SEIMBANG (Pilih Lokasi Terdekat)"

        ws.cell(row=r, column=2, value=idx).number_format = "#,##0"
        ws.cell(row=r, column=3, value=jname)
        ws.cell(row=r, column=4, value=st["k_pusat"]).number_format = '#,##0" org"'
        ws.cell(row=r, column=5, value=st["k_daerah"]).number_format = '#,##0" org"'
        ws.cell(row=r, column=6, value=st["k_jatim"]).number_format = '#,##0" org"'
        ws.cell(row=r, column=7, value=avg_gp if avg_gp > 0 else "-").number_format = '"Rp "#,##0'
        ws.cell(row=r, column=8, value=avg_gd if avg_gd > 0 else "-").number_format = '"Rp "#,##0'
        ws.cell(row=r, column=9, value=diff_g if (avg_gp > 0 and avg_gd > 0) else "-").number_format = '+"Rp "#,##0;-"Rp "#,##0;"Rp 0"'
        ws.cell(row=r, column=10, value=avg_pp if avg_pp > 0 else "-").number_format = "0.0"
        ws.cell(row=r, column=11, value=avg_pd if avg_pd > 0 else "-").number_format = "0.0"
        ws.cell(row=r, column=12, value=avg_roid if avg_roid > 0 else "-").number_format = "0.0"
        ws.cell(row=r, column=13, value=rekom)

        for col_i in range(2, 14):
            cell = ws.cell(row=r, column=col_i)
            cell.fill = r_fill
            cell.border = thin_border
            if col_i == 3:
                cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            elif col_i == 13:
                cell.font = Font(
                    name="Calibri",
                    size=10,
                    bold=True,
                    color="15803D" if "ARBITRASE DAERAH" in rekom else ("1D4ED8" if "PUSAT" in rekom else "334155"),
                )
            else:
                cell.font = Font(name="Calibri", size=10, color="1E293B")
            cell.alignment = Alignment(horizontal="center" if col_i not in (3, 13) else "left", vertical="center", wrap_text=True)

    # --- TABEL 3: APPLICANT VELOCITY & PROYEKSI PENUTUPAN IG BKN ---
    vel_title_r = arb_hdr_r + len(sorted_arb) + 2
    vel_hdr_r = vel_title_r + 1
    ws.row_dimensions[vel_title_r].height = 24
    t3 = ws.cell(
        row=vel_title_r,
        column=2,
        value=f"3. TIME-SERIES APPLICANT VELOCITY & PROYEKSI PENUTUPAN ({prev_lbl} → {curr_lbl} | Target Tutup: 21 Des 2026)",
    )
    t3.font = sec_font

    ws.row_dimensions[vel_hdr_r].height = 28
    vel_headers = [
        (2, "No."),
        (3, "Instansi (IG BKN)"),
        (4, "Pelamar Awal"),
        (5, "Pelamar Kini"),
        (6, "Sudah Submit"),
        (7, "% Submit"),
        (8, "Laju +Pelamar/Hari"),
        (9, "Laju +Submit/Hari"),
        (10, "Rasio Kursi Kini"),
        (11, "Rasio Submit Kini"),
        (12, "Proyeksi Pelamar (21 Des)"),
        (13, "Deteksi Sleeping Giant & Proyeksi Akhir"),
    ]
    for col_i, h_txt in vel_headers:
        c = ws.cell(row=vel_hdr_r, column=col_i, value=h_txt)
        c.font = hdr_font
        c.fill = PatternFill(fill_type="solid", fgColor="1E3A8A")
        c.border = thin_border
        c.alignment = Alignment(horizontal="center" if col_i not in (3, 13) else "left", vertical="center", wrap_text=True)

    for idx, vrec in enumerate(velocity_records, start=1):
        r = vel_hdr_r + idx
        r_fill = zebra_fill if idx % 2 == 0 else white_fill
        ws.row_dimensions[r].height = 25

        proj_txt = (
            f"{vrec['sg_status']}  |  Est. Akhir: 1 : {vrec['proj_rasio']:,.1f}".replace(".", ",")
            if vrec["kuota_db"] > 0
            else vrec["sg_status"]
        )

        ws.cell(row=r, column=2, value=idx).number_format = "#,##0"
        ws.cell(row=r, column=3, value=vrec["instansi"])
        ws.cell(row=r, column=4, value=vrec["pel_prev"]).number_format = "#,##0"
        ws.cell(row=r, column=5, value=vrec["pel_curr"]).number_format = "#,##0"
        ws.cell(row=r, column=6, value=vrec["sub_curr"]).number_format = "#,##0"
        ws.cell(row=r, column=7, value=vrec["pct_sub"]).number_format = "0.0%"
        ws.cell(row=r, column=8, value=int(round(vrec["vel_pel"]))).number_format = '+#,##0"/hr"'
        ws.cell(row=r, column=9, value=int(round(vrec["vel_sub"]))).number_format = '+#,##0"/hr"'
        ws.cell(row=r, column=10, value=f"1 : {vrec['rasio_kursi_now']:,.2f}".replace(".", ",") if vrec["kuota_db"] > 0 else "-")
        ws.cell(row=r, column=11, value=f"1 : {vrec['rasio_submit_now']:,.2f}".replace(".", ",") if vrec["kuota_db"] > 0 else "-")
        ws.cell(row=r, column=12, value=vrec["proj_pel"]).number_format = "#,##0"
        ws.cell(row=r, column=13, value=proj_txt)

        for col_i in range(2, 14):
            cell = ws.cell(row=r, column=col_i)
            cell.fill = r_fill
            cell.border = thin_border
            if col_i == 3:
                cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            elif col_i == 13:
                is_sg = "SLEEPING GIANT" in vrec["sg_status"]
                cell.font = Font(name="Calibri", size=10, bold=True, color="B91C1C" if is_sg else "0F766E")
                if is_sg:
                    cell.fill = PatternFill(fill_type="solid", fgColor="FEE2E2")
            elif col_i in (5, 12):
                cell.font = Font(name="Calibri", size=10, bold=True, color="1E3A8A")
            else:
                cell.font = Font(name="Calibri", size=10, color="1E293B")
            cell.alignment = Alignment(horizontal="center" if col_i not in (3, 13) else "left", vertical="center", wrap_text=True)


def run_advanced_pipeline(wb, conn, pengadaan, global_ranked, scrape_display, helpers):
    """Jalankan seluruh modul analitik lanjutan pada workbook."""
    if not global_ranked:
        return

    velocity_records, prev_lbl, curr_lbl = build_velocity_records(conn, pengadaan)
    vel_by_db_key = {v["db_key"]: v for v in velocity_records}
    kuota_db_map, avg_prodi_map = load_db_instansi_aggregates(conn, pengadaan)
    limpahan_map, opt_rows = compute_exact_unit_limpahan_map(conn, pengadaan, global_ranked)

    max_gaji_global = max(
        (int((int(x.get("gaji_min") or 0) + int(x.get("gaji_max") or x.get("gaji_min") or 0)) / 2) for x in global_ranked),
        default=1,
    ) or 1
    max_tiket_global = max((int(x.get("jumlah") or 0) * 3 for x in global_ranked), default=1) or 1

    # Hitung metrik per item terlebih dahulu agar bisa dipakai di seluruh tab
    for it in global_ranked:
        db_key = _norm_instansi_key(it.get("instansi"))
        kuota_form = int(it.get("jumlah") or 0)
        tiket_skb = kuota_form * 3
        jml_prodi = max(len([p for p in str(it.get("nama_pendidikan") or "").split("|") if p.strip()]), 1)

        gmin = int(it.get("gaji_min") or 0)
        gmax = int(it.get("gaji_max") or gmin)
        gaji_tengah = int(round((gmin + gmax) / 2)) if (gmin > 0 or gmax > 0) else 0

        f_score_100, f_cat = compute_filter_alami_100(it, helpers)

        vrec = vel_by_db_key.get(db_key)
        q_inst = kuota_db_map.get(db_key, 0)
        avg_p_inst = avg_prodi_map.get(db_key, float(jml_prodi))

        if vrec and q_inst > 0:
            pangsa_kuota = kuota_form / q_inst
            rasio_sub_inst = vrec["rasio_submit_now"]
            jf_up = (it.get("jenis_formasi") or "").upper()
            if "DISABILITAS" in jf_up:
                w_jenis = 0.08
            elif "LULUSAN TERBAIK" in jf_up or "CUMLAUDE" in jf_up:
                w_jenis = 0.22
            elif "PUTRA" in jf_up or "PAPUA" in jf_up or "KALIMANTAN" in jf_up:
                w_jenis = 0.15
            else:
                w_jenis = 1.0

            prodi_factor = (jml_prodi / max(avg_p_inst, 1.0)) ** 0.65
            est_submit_form = max(1, int(round(vrec["sub_curr"] * pangsa_kuota * prodi_factor * w_jenis)))
            est_rasio_skb = est_submit_form / max(tiket_skb, 1)
        else:
            pangsa_kuota = (kuota_form / q_inst) if q_inst > 0 else 0.0
            rasio_sub_inst = None
            est_rasio_skb = (float(it["rasio"]) / 3.0) if it.get("rasio") is not None else None

        import math
        comp_gaji = gaji_tengah / max_gaji_global
        comp_tiket = tiket_skb / max_tiket_global
        comp_prodi = 1.0 / jml_prodi
        comp_filter = f_score_100 / 100.0
        comp_density = (1.0 / (1.0 + math.log1p(max(rasio_sub_inst, 0.0)))) if rasio_sub_inst is not None else 0.5

        roi_score = round(
            100.0 * (0.35 * comp_gaji + 0.25 * comp_tiket + 0.20 * comp_prodi + 0.10 * comp_filter + 0.10 * comp_density),
            1,
        )

        unit_key = (
            (it.get("instansi") or "").strip(),
            (it.get("nama_jabatan") or "").strip(),
            (it.get("lokasi") or "").strip(),
            (it.get("nama_pendidikan") or "").strip(),
        )

        it["_tiket_skb"] = tiket_skb
        it["_jml_prodi"] = jml_prodi
        it["_pangsa_kuota"] = pangsa_kuota
        it["_rasio_sub_inst"] = rasio_sub_inst
        it["_est_rasio_skb_riil"] = est_rasio_skb
        it["_gaji_tengah"] = gaji_tengah
        it["_filter_score_100"] = f_score_100
        it["_filter_cat"] = f_cat
        it["_roi_score"] = roi_score
        it["_limpahan_pasal40"] = limpahan_map.get(unit_key, "-")

    # Peta item per sheet
    sheet_items_map = {"Semua Formasi": global_ranked}
    by_sheet = defaultdict(list)
    for it in global_ranked:
        if it.get("_sheet_name"):
            by_sheet[it["_sheet_name"]].append(it)
    for sname, s_items in by_sheet.items():
        sheet_items_map[sname] = s_items

    for sname in wb.sheetnames:
        if sname.startswith("Prioritas"):
            prio_ws = wb[sname]
            prio_items = []
            for r in range(DATA_START_ROW, prio_ws.max_row + 1):
                inst_v = prio_ws.cell(row=r, column=1).value
                jab_v = prio_ws.cell(row=r, column=2).value
                lok_v = prio_ws.cell(row=r, column=9).value
                matched = next(
                    (x for x in global_ranked if x.get("instansi") == inst_v and x.get("nama_jabatan") == jab_v and x.get("lokasi") == lok_v),
                    global_ranked[min(r - DATA_START_ROW, len(global_ranked) - 1)],
                )
                prio_items.append(matched)
            sheet_items_map[sname] = prio_items

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(fill_type="solid", fgColor="1B365D")
    header_border = Border(bottom=Side(style="medium", color="1B365D"))
    thin_side = Side(style="thin", color="D9D9D9")
    row_border = Border(bottom=thin_side, right=thin_side)

    col_map_master = {}

    for sname, s_items in sheet_items_map.items():
        if sname not in wb.sheetnames:
            continue
        ws = wb[sname]
        header_row = DATA_START_ROW - 1
        old_max_col = ws.max_column

        existing_headers = {}
        for c_i in range(1, old_max_col + 1):
            val = str(ws.cell(row=header_row, column=c_i).value or "").strip()
            if val:
                existing_headers[val] = get_column_letter(c_i)

        # Pastikan kolom dasar Tiket SKB & Jml Prodi tersedia jika belum ditambahkan ig_bkn_stats
        extra_cols = []
        if "Tiket SKB (3x)" not in existing_headers:
            extra_cols.append(("Tiket SKB (3x)", 15, "tiket_skb"))
        if "Jml Prodi" not in existing_headers:
            extra_cols.append(("Jml Prodi", 13, "jml_prodi"))

        extra_cols.extend([
            ("Pangsa Kuota Instansi", 18, "pangsa_kuota"),
            ("Est. Rasio SKB Riil", 18, "est_rasio_skb"),
            ("Gaji Tengah (Rp)", 18, "gaji_tengah"),
            ("Batas Usia (Thn)", 15, "usia_max"),
            ("Ikatan Dinas", 26, "ikatan_dinas"),
            ("Struktur SKB Terdeteksi", 30, "struktur_skb"),
            ("Skor Filter Alami (0-100)", 19, "filter_score_100"),
            ("Kategori Filter Alami", 18, "filter_cat"),
            ("Limpahan Pasal 40", 24, "limpahan_pasal40"),
            ("Indeks ROI (0-100)", 18, "roi_score"),
        ])

        for rng in list(ws.merged_cells.ranges):
            if rng.min_row == 1 and rng.max_row == 1 and rng.min_col == 3:
                ws.unmerge_cells(str(rng))

        start_new_col = old_max_col + 1
        for idx_nc, (h_title, col_w, _) in enumerate(extra_cols):
            c_idx = start_new_col + idx_nc
            c_let = get_column_letter(c_idx)
            ws.column_dimensions[c_let].width = col_w
            h_cell = ws.cell(row=header_row, column=c_idx, value=h_title)
            h_cell.font = header_font
            h_cell.fill = header_fill
            h_cell.border = header_border
            h_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            existing_headers[h_title] = c_let

        new_max_col = old_max_col + len(extra_cols)
        new_last_let = get_column_letter(new_max_col)
        ws.merge_cells(start_row=1, start_column=3, end_row=1, end_column=new_max_col)
        ctx_fill = PatternFill(fill_type="solid", fgColor="F8FAFC")
        ctx_border = Border(bottom=Side(style="thin", color="CBD5E1"))
        for c_i in range(3, new_max_col + 1):
            c1_cell = ws.cell(row=1, column=c_i)
            c1_cell.fill = ctx_fill
            c1_cell.border = ctx_border

        last_data_r = DATA_START_ROW + len(s_items) - 1

        for idx_it, item in enumerate(s_items):
            r = DATA_START_ROW + idx_it
            for idx_nc, (_, _, field_key) in enumerate(extra_cols):
                c_idx = start_new_col + idx_nc
                cell = ws.cell(row=r, column=c_idx)
                cell.border = row_border

                if field_key == "tiket_skb":
                    cell.value = item["_tiket_skb"]
                    cell.font = Font(name="Calibri", size=11, bold=True, color="0F766E")
                    cell.number_format = '#,##0" peserta"'
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif field_key == "jml_prodi":
                    cell.value = item["_jml_prodi"]
                    cell.font = Font(name="Calibri", size=11, bold=True, color="1E293B")
                    cell.number_format = '#,##0" prodi"'
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif field_key == "pangsa_kuota":
                    cell.value = item["_pangsa_kuota"]
                    cell.font = Font(name="Calibri", size=10, color="334155")
                    cell.number_format = "0.00%"
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif field_key == "est_rasio_skb":
                    er = item["_est_rasio_skb_riil"]
                    cell.value = f"1 : {er:,.2f}".replace(".", ",") if er is not None else "-"
                    cell.font = Font(
                        name="Calibri",
                        size=11,
                        bold=True,
                        color="15803D" if (er is not None and er <= 2.0) else ("1D4ED8" if (er is not None and er <= 6.0) else "B91C1C"),
                    )
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif field_key == "gaji_tengah":
                    gt = item["_gaji_tengah"]
                    cell.value = gt if gt > 0 else "-"
                    cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
                    if gt > 0:
                        cell.number_format = '"Rp "#,##0'
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif field_key == "usia_max":
                    u_max = item.get("usia_max")
                    u_val = int(u_max) if u_max is not None else "-"
                    cell.value = u_val
                    cell.font = Font(name="Calibri", size=11, bold=True, color="B91C1C" if (isinstance(u_val, int) and u_val < 35) else "0F172A")
                    if isinstance(u_val, int):
                        cell.number_format = '#,##0" thn"'
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif field_key == "ikatan_dinas":
                    ik_txt = helpers["extract_ikatan_dinas"](item.get("syarat_json"), item.get("jobdesc") or "")
                    cell.value = ik_txt
                    cell.font = Font(name="Calibri", size=10, color="1E293B")
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                elif field_key == "struktur_skb":
                    sk_txt = helpers["extract_struktur_skb"](
                        item.get("syarat_json"),
                        item.get("jobdesc") or "",
                        item.get("_tipe_penempatan") or "Pusat",
                    )
                    cell.value = sk_txt
                    cell.font = Font(name="Calibri", size=10, bold=("+" in sk_txt), color="0F766E" if "+" in sk_txt else "334155")
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                elif field_key == "filter_score_100":
                    fs = item["_filter_score_100"]
                    cell.value = fs
                    cell.font = Font(name="Calibri", size=11, bold=True, color="15803D" if fs >= 60 else ("B45309" if fs >= 30 else "64748B"))
                    cell.number_format = '0" / 100"'
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif field_key == "filter_cat":
                    fcat = item["_filter_cat"]
                    cell.value = fcat
                    cell.font = Font(name="Calibri", size=10, bold=True, color="15803D" if fcat == "BENTENG TINGGI" else ("B45309" if fcat == "FILTER SEDANG" else "64748B"))
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif field_key == "limpahan_pasal40":
                    ltxt = item["_limpahan_pasal40"]
                    cell.value = ltxt
                    is_limp = ltxt != "-"
                    cell.font = Font(name="Calibri", size=10, bold=is_limp, color="15803D" if is_limp else "64748B")
                    if is_limp:
                        cell.fill = PatternFill(fill_type="solid", fgColor="DCFCE7")
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                elif field_key == "roi_score":
                    cell.value = item["_roi_score"]
                    cell.font = Font(name="Calibri", size=11, bold=True, color="5B21B6")
                    cell.number_format = "0.0"
                    cell.alignment = Alignment(horizontal="center", vertical="center")

        usia_let = existing_headers["Batas Usia (Thn)"]
        flt_let = existing_headers["Skor Filter Alami (0-100)"]
        roi_let = existing_headers["Indeks ROI (0-100)"]

        ws.conditional_formatting.add(
            f"{usia_let}{DATA_START_ROW}:{usia_let}{last_data_r}",
            CellIsRule(operator="lessThan", formula=["35"], fill=PatternFill(fill_type="solid", fgColor="FEE2E2")),
        )
        ws.conditional_formatting.add(
            f"{flt_let}{DATA_START_ROW}:{flt_let}{last_data_r}",
            CellIsRule(operator="greaterThanOrEqual", formula=["60"], fill=PatternFill(fill_type="solid", fgColor="DCFCE7")),
        )
        ws.conditional_formatting.add(
            f"{roi_let}{DATA_START_ROW}:{roi_let}{last_data_r}",
            CellIsRule(operator="greaterThanOrEqual", formula=["60"], fill=PatternFill(fill_type="solid", fgColor="EDE9FE")),
        )

        ws.auto_filter.ref = f"A{header_row}:{new_last_let}{last_data_r}"

        if sname == "Semua Formasi":
            col_map_master = existing_headers

    if "Dashboard" in wb.sheetnames:
        build_optimalisasi_section_exact(wb["Dashboard"], opt_rows)

    if col_map_master:
        build_simulasi_sheet_upgraded(wb, global_ranked, scrape_display, col_map_master, helpers["add_sheet_nav_bar"])

    build_analisis_strategis_sheet(
        wb,
        global_ranked,
        velocity_records,
        prev_lbl,
        curr_lbl,
        scrape_display,
        helpers["add_sheet_nav_bar"],
    )


def build_simulasi_sheet_upgraded(wb, global_ranked, scrape_display, col_map_master, add_nav_fn):
    """Bangun sheet interaktif Simulasi Pilihan (5 Formasi + Kalkulator SKD 40% & SKB 60%)."""
    if "Simulasi Pilihan" in wb.sheetnames:
        del wb["Simulasi Pilihan"]
    sim_ws = wb.create_sheet(title="Simulasi Pilihan", index=2)
    sim_ws.views.sheetView[0].showGridLines = True

    add_nav_fn(
        sim_ws,
        8,
        f"SIMULASI 5 FORMASI INCARAN & KALKULATOR INTEGRASI NILAI (SKD 40% + SKB 60%)  |  Data Scrape: {scrape_display}",
    )

    widths = {"A": 3, "B": 30, "C": 26, "D": 26, "E": 26, "F": 26, "G": 26, "H": 30}
    for col_l, w in widths.items():
        sim_ws.column_dimensions[col_l].width = w

    thin_border = Border(
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
    )
    hdr_fill = PatternFill(fill_type="solid", fgColor="1B365D")
    sub_fill = PatternFill(fill_type="solid", fgColor="0F766E")
    input_fill = PatternFill(fill_type="solid", fgColor="FEF9C3")
    zebra_fill = PatternFill(fill_type="solid", fgColor="F8FAFC")
    white_fill = PatternFill(fill_type="solid", fgColor="FFFFFF")
    result_fill = PatternFill(fill_type="solid", fgColor="EDE9FE")

    sim_ws.row_dimensions[2].height = 8
    sim_ws.row_dimensions[3].height = 24
    t1 = sim_ws.cell(row=3, column=2, value="1. PERBANDINGAN 5 FORMASI INCARAN (PILIH NOMOR BARIS DARI TAB 'SEMUA FORMASI')")
    t1.font = Font(name="Calibri", size=11, bold=True, color="1B365D")

    sim_ws.row_dimensions[4].height = 28
    sim_ws.cell(row=4, column=2, value="Parameter Perbandingan").font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    sim_ws.cell(row=4, column=2).fill = hdr_fill
    sim_ws.cell(row=4, column=2).border = thin_border
    sim_ws.cell(row=4, column=2).alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for p_idx in range(1, 6):
        c = sim_ws.cell(row=4, column=2 + p_idx, value=f"Pilihan #{p_idx}")
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = hdr_fill
        c.border = thin_border
        c.alignment = Alignment(horizontal="center", vertical="center")

    note_hdr = sim_ws.cell(row=4, column=8, value="Catatan Strategis")
    note_hdr.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    note_hdr.fill = sub_fill
    note_hdr.border = thin_border
    note_hdr.alignment = Alignment(horizontal="center", vertical="center")

    n_master = len(global_ranked)
    last_master_r = DATA_START_ROW + n_master - 1

    sim_ws.column_dimensions["Z"].hidden = True
    for idx_r in range(n_master):
        sim_ws.cell(row=DATA_START_ROW + idx_r, column=26, value=DATA_START_ROW + idx_r)

    ranked_by_roi = sorted(
        enumerate(global_ranked, start=DATA_START_ROW),
        key=lambda pair: (-float(pair[1].get("_roi_score", 0.0)), pair[0]),
    )
    default_rows = [pair[0] for pair in ranked_by_roi[:5]]
    while len(default_rows) < 5:
        default_rows.append(DATA_START_ROW)

    sim_ws.row_dimensions[5].height = 26
    lbl5 = sim_ws.cell(row=5, column=2, value="Nomor Baris ('Semua Formasi')")
    lbl5.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    lbl5.fill = input_fill
    lbl5.border = thin_border
    lbl5.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    dv = DataValidation(
        type="list",
        formula1=f"=$Z${DATA_START_ROW}:$Z${last_master_r}",
        allow_blank=False,
    )
    sim_ws.add_data_validation(dv)

    for p_idx in range(5):
        cell = sim_ws.cell(row=5, column=3 + p_idx, value=default_rows[p_idx])
        cell.font = Font(name="Calibri", size=11, bold=True, color="1D4ED8")
        cell.fill = input_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="center", vertical="center")
        dv.add(cell)

    n5 = sim_ws.cell(row=5, column=8, value="Klik sel kuning untuk ganti baris formasi")
    n5.font = Font(name="Calibri", size=9, italic=True, color="475569")
    n5.fill = input_fill
    n5.border = thin_border
    n5.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    spec_rows = [
        ("Instansi", col_map_master["Instansi"], "@", "Bobot pertimbangan unit kerja"),
        ("Jabatan", col_map_master["Jabatan"], "@", "Nama jabatan fungsional/pelaksana"),
        ("Jenis Formasi", col_map_master["Jenis Formasi"], "@", "Umum / Lulusan Terbaik / Disabilitas"),
        ("Lokasi Penempatan", col_map_master["Lokasi Penempatan"], "@", "Unit kerja penempatan"),
        ("Penempatan", col_map_master["Penempatan"], "@", "Pusat vs Daerah"),
        ("Kuota Kebutuhan", col_map_master["Kebutuhan"], '#,##0" orang"', "Jumlah kursi formasi"),
        ("Tiket SKB (3x)", col_map_master["Tiket SKB (3x)"], '#,##0" peserta"', "Batas peserta lolos SKD ke SKB"),
        ("Jml Prodi", col_map_master["Jml Prodi"], '#,##0" prodi"', "Makin sedikit makin kecil persaingan"),
        ("Est. Rasio SKB Riil", col_map_master["Est. Rasio SKB Riil"], "@", "Estimasi pesaing submit per tiket SKB"),
        ("Estimasi Gaji", col_map_master["Estimasi Gaji"], "@", "Rentang penghasilan bulanan"),
        ("Batas Usia (Thn)", col_map_master["Batas Usia (Thn)"], '#,##0" thn"', "Maksimal usia pelamar"),
        ("Ikatan Dinas", col_map_master["Ikatan Dinas"], "@", "Durasi wajib mengabdi tanpa pindah"),
        ("Struktur SKB Terdeteksi", col_map_master["Struktur SKB Terdeteksi"], "@", "Komponen tes SKB (bobot 60%)"),
        ("Skor Filter Alami (0-100)", col_map_master["Skor Filter Alami (0-100)"], '0" / 100"', "Hambatan syarat administrasi (TOEFL/IPK/Akred)"),
        ("Limpahan Pasal 40", col_map_master["Limpahan Pasal 40"], "@", "Potensi limpahan kursi khusus di unit sama"),
        ("Indeks ROI (0-100)", col_map_master["Indeks ROI (0-100)"], "0.0", "Skor komposit gaji, kuota, prodi & filter"),
    ]

    for offset, (label, m_col, num_fmt, hint) in enumerate(spec_rows):
        r = 6 + offset
        is_highlight = label == "Indeks ROI (0-100)"
        r_fill = result_fill if is_highlight else (zebra_fill if offset % 2 == 1 else white_fill)
        sim_ws.row_dimensions[r].height = 28 if label in ("Lokasi Penempatan", "Struktur SKB Terdeteksi", "Jabatan") else 24

        c_lbl = sim_ws.cell(row=r, column=2, value=label)
        c_lbl.font = Font(name="Calibri", size=10, bold=True, color="5B21B6" if is_highlight else "0F172A")
        c_lbl.fill = r_fill
        c_lbl.border = thin_border
        c_lbl.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        for p_idx in range(5):
            col_let = get_column_letter(3 + p_idx)
            formula = f'=IFERROR(INDEX(\'Semua Formasi\'!${m_col}${DATA_START_ROW}:${m_col}${last_master_r}, {col_let}$5 - {DATA_START_ROW - 1}), "-")'
            c_val = sim_ws.cell(row=r, column=3 + p_idx, value=formula)
            c_val.font = Font(
                name="Calibri",
                size=11 if is_highlight else 10,
                bold=is_highlight or label in ("Instansi", "Kuota Kebutuhan", "Tiket SKB (3x)", "Estimasi Gaji", "Est. Rasio SKB Riil"),
                color="5B21B6" if is_highlight else "0F172A",
            )
            c_val.number_format = num_fmt
            c_val.fill = r_fill
            c_val.border = thin_border
            c_val.alignment = Alignment(
                horizontal="center" if num_fmt != "@" or label in ("Jenis Formasi", "Penempatan", "Est. Rasio SKB Riil", "Limpahan Pasal 40") else "left",
                vertical="center",
                wrap_text=True,
            )

        c_hint = sim_ws.cell(row=r, column=8, value=hint)
        c_hint.font = Font(name="Calibri", size=9, italic=True, color="475569")
        c_hint.fill = r_fill
        c_hint.border = thin_border
        c_hint.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    # Bagian 2: Kalkulator Integrasi SKD (40%) + SKB (60%)
    calc_title_r = 6 + len(spec_rows) + 2
    sim_ws.row_dimensions[calc_title_r].height = 24
    t2 = sim_ws.cell(row=calc_title_r, column=2, value="2. KALKULATOR SIMULASI NILAI AKHIR INTEGRASI (SKD 40% + SKB 60%)")
    t2.font = Font(name="Calibri", size=11, bold=True, color="1B365D")

    calc_hdr_r = calc_title_r + 1
    sim_ws.row_dimensions[calc_hdr_r].height = 26
    for c_i, h_t in ((2, "Komponen Nilai"), (3, "Target / Simulasi Anda"), (4, "Ambang Batas / Maks"), (5, "Keterangan Aturan")):
        c = sim_ws.cell(row=calc_hdr_r, column=c_i, value=h_t)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = sub_fill
        c.border = thin_border
        c.alignment = Alignment(horizontal="center" if c_i in (3, 4) else "left", vertical="center", indent=1 if c_i == 2 else 0)
    sim_ws.merge_cells(start_row=calc_hdr_r, start_column=5, end_row=calc_hdr_r, end_column=8)
    for c_i in range(6, 9):
        sim_ws.cell(row=calc_hdr_r, column=c_i).fill = sub_fill
        sim_ws.cell(row=calc_hdr_r, column=c_i).border = thin_border

    r_twk = calc_hdr_r + 1
    r_tiu = r_twk + 1
    r_tkp = r_tiu + 1
    r_skd_tot = r_tkp + 1
    r_skd_pg = r_skd_tot + 1
    r_skd_100 = r_skd_pg + 1
    r_skb_cat = r_skd_100 + 1
    r_skb_non = r_skb_cat + 1
    r_skb_w = r_skb_non + 1
    r_skb_100 = r_skb_w + 1
    r_final = r_skb_100 + 1

    calc_defs = [
        (r_twk, "Skor TWK (Tes Wawasan Kebangsaan)", 105, "PG: 65 | Maks: 150", "30 soal x 5 poin", True, "#,##0"),
        (r_tiu, "Skor TIU (Tes Intelegensia Umum)", 140, "PG: 80 (Cum Laude: 85) | Maks: 175", "35 soal x 5 poin", True, "#,##0"),
        (r_tkp, "Skor TKP (Tes Karakteristik Pribadi)", 195, "PG: 166 | Maks: 225", "45 soal x 1-5 poin", True, "#,##0"),
        (r_skd_tot, "Total Skor SKD Mentah", f"=SUM(C{r_twk}:C{r_tkp})", "Maks: 550", "Akumulasi TWK + TIU + TKP", False, "#,##0"),
        (r_skd_pg, "Status Passing Grade SKD (Jalur Umum)", f'=IF(AND(C{r_twk}>=65,C{r_tiu}>=80,C{r_tkp}>=166),"LULUS AMBANG BATAS","TIDAK LULUS PG")', "Wajib Lulus Ketiganya", "Syarat masuk pemeringkatan 3x kuota", False, "@"),
        (r_skd_100, "Skor SKD Terkonversi (Skala 100)", f"=ROUND((C{r_skd_tot}/550)*100, 2)", "Bobot Akhir: 40%", "Kontribusi SKD = 40% x Skor SKD Skala 100", False, "0.00"),
        (r_skb_cat, "Skor SKB CAT BKN (Skala 100)", 78.0, "Skala 0 - 100", "Ujian utama berbasis CAT BKN", True, "0.00"),
        (r_skb_non, "Skor SKB Tambahan Non-CAT (Skala 100)", 82.0, "Skala 0 - 100", "Isi 0 jika instansi hanya memakai CAT BKN", True, "0.00"),
        (r_skb_w, "Bobot SKB Non-CAT (%)", 0.0, "0% - 50%", "0% jika murni CAT; maks 50% (PermenPANRB 18/2026)", True, "0%"),
        (r_skb_100, "Skor SKB Gabungan (Skala 100)", f"=ROUND(C{r_skb_cat}*(1-C{r_skb_w}) + C{r_skb_non}*C{r_skb_w}, 2)", "Bobot Akhir: 60%", "Gabungan proporsional CAT + Non-CAT", False, "0.00"),
        (r_final, "NILAI AKHIR INTEGRASI (SKD 40% + SKB 60%)", f"=ROUND(C{r_skd_100}*0.40 + C{r_skb_100}*0.60, 2)", "Skala 0 - 100", "Penentu kelulusan akhir CPNS", False, "0.00"),
    ]

    for r, lbl, val, pg_txt, desc_txt, is_in, n_fmt in calc_defs:
        sim_ws.row_dimensions[r].height = 25 if r != r_final else 29
        sim_ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        fill_use = result_fill if r == r_final else (input_fill if is_in else white_fill)

        c2 = sim_ws.cell(row=r, column=2, value=lbl)
        c2.font = Font(name="Calibri", size=11 if r == r_final else 10, bold=(r in (r_skd_tot, r_skd_pg, r_skd_100, r_skb_100, r_final)), color="5B21B6" if r == r_final else "0F172A")
        c2.fill = fill_use
        c2.border = thin_border
        c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        c3 = sim_ws.cell(row=r, column=3, value=val)
        c3.font = Font(name="Calibri", size=12 if r == r_final else 10, bold=True, color="5B21B6" if r == r_final else ("1D4ED8" if is_in else "0F172A"))
        c3.fill = fill_use
        c3.border = thin_border
        c3.number_format = n_fmt
        c3.alignment = Alignment(horizontal="center", vertical="center")

        c4 = sim_ws.cell(row=r, column=4, value=pg_txt)
        c4.font = Font(name="Calibri", size=10, color="334155")
        c4.fill = fill_use
        c4.border = thin_border
        c4.alignment = Alignment(horizontal="center", vertical="center")

        c5 = sim_ws.cell(row=r, column=5, value=desc_txt)
        c5.font = Font(name="Calibri", size=9, italic=True, color="475569")
        c5.fill = fill_use
        c5.border = thin_border
        c5.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for c_extra in range(6, 9):
            sim_ws.cell(row=r, column=c_extra).fill = fill_use
            sim_ws.cell(row=r, column=c_extra).border = thin_border
