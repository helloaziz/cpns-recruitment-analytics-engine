#!/usr/bin/env python3
"""Ringkasan cepat & perbandingan instansi per wilayah dari data/pemantau.db (0 request API)."""

import argparse
import io
import re
import sqlite3
import sys
from collections import defaultdict
from contextlib import redirect_stdout
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import export_excel as ex  # noqa: E402


def resolve_silent(conn, pengadaan, jenis_list, edu_query):
    edu_list = ex.parse_edu_list(edu_query)
    buf = io.StringIO()
    with redirect_stdout(buf):
        terms = ex.resolve_edu_terms(conn, pengadaan, "", "", "", jenis_list, edu_list)
    if terms:
        return terms, False

    all_terms = ex.get_unique_pendidikan_terms(conn, pengadaan, jenis_list)
    target_stratas = {
        ex.extract_strata(ex.normalize_edu_text(e))
        for e in edu_list
        if ex.extract_strata(ex.normalize_edu_text(e))
    }
    raw_words = [
        w for e in edu_list
        for w in re.findall(r"[a-z0-9]+", ex.strip_strata_prefix(ex.normalize_edu_text(e)))
        if len(w) >= 4 and w not in ("ilmu", "studi", "program")
    ]
    broad = []
    for cand in all_terms:
        c_norm = ex.normalize_edu_text(cand)
        if target_stratas and ex.extract_strata(c_norm) not in target_stratas:
            continue
        if any(w in c_norm for w in raw_words):
            broad.append(cand)
    return broad[:25], True


def filter_rows_by_region(rows, region_mode, custom_area=""):
    if not region_mode and not custom_area:
        return rows, "Nasional (Semua Wilayah)"

    if region_mode == "madiun":
        filtered = [r for r in rows if ex.classify_geo_meta(r)["is_madiun_raya"]]
        return filtered, "Madiun Raya (Madiun, Magetan, Ngawi, Ponorogo, Pacitan)"
    if region_mode == "jatim":
        filtered = [r for r in rows if ex.classify_geo_meta(r)["is_jatim"]]
        return filtered, "Provinsi Jawa Timur"
    if region_mode == "jakarta":
        filtered = [r for r in rows if ex.classify_geo_meta(r)["is_pusat_jkt"]]
        return filtered, "DKI Jakarta (Pusat)"
    if region_mode == "cekpdf":
        filtered = [r for r in rows if ex.classify_geo_meta(r)["is_cek_pdf"]]
        return filtered, "Wilayah / Kode Regional (Cek PDF)"

    geo_f = ex.parse_geo_filter("", custom_area)
    filtered = [r for r in rows if ex.match_geo_filter(r, geo_f) and not ex.classify_geo_meta(r)["is_cek_pdf"]]
    return filtered, f"Wilayah: {custom_area}"


def print_region_comparison(rows, track_title, jenis_list, region_label, is_broad):
    suffix = " [Rumpun Serumpun]" if is_broad else ""
    print(f"\n>>> {track_title}{suffix}  |  Target: {region_label}")
    if not rows:
        print("    Belum ada formasi yang cocok di wilayah ini.")
        return

    inst_map = defaultdict(
        lambda: {
            "paket": 0,
            "kuota": 0,
            "gaji_max": 0,
            "jabatans": set(),
            "lokasi_sample": set(),
            "best_rasio": None,
        }
    )
    for r in rows:
        inst = r.get("instansi") or "-"
        rec = inst_map[inst]
        rec["paket"] += 1
        rec["kuota"] += int(r.get("jumlah") or 0)
        gmax = int(r.get("gaji_max") or 0)
        if gmax > rec["gaji_max"]:
            rec["gaji_max"] = gmax
        if r.get("nama_jabatan"):
            rec["jabatans"].add(r["nama_jabatan"].strip())
        if r.get("lokasi"):
            rec["lokasi_sample"].add(r["lokasi"].strip())
        if r.get("rasio") is not None:
            rv = float(r["rasio"])
            if rec["best_rasio"] is None or rv < rec["best_rasio"]:
                rec["best_rasio"] = rv

    sorted_inst = sorted(
        inst_map.items(),
        key=lambda kv: (
            0 if kv[1]["best_rasio"] is not None else 1,
            kv[1]["best_rasio"] if kv[1]["best_rasio"] is not None else 999999999.0,
            -kv[1]["kuota"],
            -kv[1]["gaji_max"],
            kv[0],
        ),
    )

    tot_paket = sum(v["paket"] for _, v in sorted_inst)
    tot_kuota = sum(v["kuota"] for _, v in sorted_inst)
    print(f"    Total ditemukan: {len(sorted_inst)} Instansi | {tot_paket} Paket | {tot_kuota:,} Kuota")
    print("-" * 102)
    print(f"{'No':>2} | {'Instansi':<36} | {'Paket':>5} | {'Kuota':>6} | {'Gaji Maks':>14} | {'Jabatan Utama'}")
    print("-" * 102)
    for idx, (iname, st) in enumerate(sorted_inst, start=1):
        short_inst = (iname[:33] + "...") if len(iname) > 36 else iname
        gaji_str = ex.format_rupiah(st["gaji_max"]) if st["gaji_max"] > 0 else "-"
        j_list = sorted(st["jabatans"])
        jab_preview = j_list[0] if j_list else "-"
        if len(j_list) > 1:
            jab_preview += f" (+{len(j_list) - 1} jabatan)"
        if st["best_rasio"] is not None:
            jab_preview += f" [Rasio {ex.format_rasio_label(st['best_rasio'])}]"
        print(
            f"{idx:>2} | {short_inst:<36} | {st['paket']:>5} | {st['kuota']:>6,} | {gaji_str:>14} | {jab_preview}"
        )
    print("-" * 102)


def summarize_track(conn, pengadaan, jenis_list, track_title, edu_query, region_mode="", custom_area=""):
    terms, is_broad = resolve_silent(conn, pengadaan, jenis_list, edu_query)
    rows = ex.fetch_rows(conn, pengadaan, "", "", "", jenis_list, terms) if terms else []

    if region_mode or custom_area:
        reg_rows, reg_label = filter_rows_by_region(rows, region_mode, custom_area)
        print_region_comparison(reg_rows, track_title, jenis_list, reg_label, is_broad)
        return

    buckets = {
        "Madiun Raya": {"inst": set(), "paket": 0, "kuota": 0, "gaji_max": 0},
        "Jawa Timur": {"inst": set(), "paket": 0, "kuota": 0, "gaji_max": 0},
        "DKI Jakarta (Pusat)": {"inst": set(), "paket": 0, "kuota": 0, "gaji_max": 0},
        "Wilayah / Kode (Cek PDF)": {"inst": set(), "paket": 0, "kuota": 0, "gaji_max": 0},
        "Nasional (Semua)": {"inst": set(), "paket": 0, "kuota": 0, "gaji_max": 0},
    }
    inst_quota = defaultdict(lambda: {"paket": 0, "kuota": 0, "gaji_max": 0})

    for r in rows:
        meta = ex.classify_geo_meta(r)
        inst = r.get("instansi") or "-"
        kuota = int(r.get("jumlah") or 0)
        gmax = int(r.get("gaji_max") or 0)

        targets = ["Nasional (Semua)"]
        if meta["is_madiun_raya"]:
            targets.append("Madiun Raya")
        if meta["is_jatim"]:
            targets.append("Jawa Timur")
        if meta["is_pusat_jkt"]:
            targets.append("DKI Jakarta (Pusat)")
        if meta.get("is_cek_pdf"):
            targets.append("Wilayah / Kode (Cek PDF)")

        for b in targets:
            buckets[b]["inst"].add(inst)
            buckets[b]["paket"] += 1
            buckets[b]["kuota"] += kuota
            if gmax > buckets[b]["gaji_max"]:
                buckets[b]["gaji_max"] = gmax

        inst_quota[inst]["paket"] += 1
        inst_quota[inst]["kuota"] += kuota
        if gmax > inst_quota[inst]["gaji_max"]:
            inst_quota[inst]["gaji_max"] = gmax

    suffix = " [Rumpun Serumpun]" if is_broad else ""
    print(f"\n>>> {track_title}{suffix}  (Filter: {', '.join(jenis_list)})")
    print("-" * 78)
    print(f"{'Wilayah / Target':<24} | {'Instansi':>8} | {'Paket':>6} | {'Kuota':>8} | {'Gaji Maks':>15}")
    print("-" * 78)
    for label in ("Madiun Raya", "Jawa Timur", "DKI Jakarta (Pusat)", "Wilayah / Kode (Cek PDF)", "Nasional (Semua)"):
        st = buckets[label]
        gaji_str = ex.format_rupiah(st["gaji_max"]) if st["gaji_max"] > 0 else "-"
        print(
            f"{label:<24} | {len(st['inst']):>8,} | {st['paket']:>6,} | "
            f"{st['kuota']:>8,} | {gaji_str:>15}"
        )
    print("-" * 78)

    if inst_quota:
        top5 = sorted(inst_quota.items(), key=lambda kv: (-kv[1]["kuota"], -kv[1]["gaji_max"], kv[0]))[:5]
        print("Top 5 Instansi (Kuota Terbanyak):")
        for idx, (iname, ist) in enumerate(top5, start=1):
            short_name = (iname[:46] + "...") if len(iname) > 49 else iname
            print(
                f"  {idx}. {short_name:<50} -> {ist['kuota']:>4,} org ({ist['paket']} paket | "
                f"maks {ex.format_rupiah(ist['gaji_max'])})"
            )


def main():
    ap = argparse.ArgumentParser(description="Ringkasan cepat formasi CPNS dari data/pemantau.db")
    ap.add_argument("--jatim", action="store_true", help="Tampilkan perbandingan instansi khusus Jawa Timur")
    ap.add_argument("--madiun", action="store_true", help="Tampilkan perbandingan instansi khusus Madiun Raya")
    ap.add_argument("--jakarta", action="store_true", help="Tampilkan perbandingan instansi khusus DKI Jakarta (Pusat)")
    ap.add_argument("--cekpdf", action="store_true", help="Tampilkan instansi berkode wilayah/regional (Cek PDF)")
    ap.add_argument("--wilayah", default="", help="Filter nama provinsi/kab-kota bebas (mis. 'Ponorogo' atau 'Jawa Barat')")
    ap.add_argument("prodi", nargs="*", help="Nama program studi opsional")
    args = ap.parse_args()

    region_mode = ""
    if args.madiun:
        region_mode = "madiun"
    elif args.jatim:
        region_mode = "jatim"
    elif args.jakarta:
        region_mode = "jakarta"
    elif args.cekpdf:
        region_mode = "cekpdf"

    db_file = Path("data/pemantau.db")
    if not db_file.exists():
        raise SystemExit("Database data/pemantau.db belum ditemukan.")

    conn = sqlite3.connect(str(db_file))
    conn.row_factory = sqlite3.Row
    conn.create_function("EDU_EXACT_MATCH", 2, ex.edu_exact_match)
    ex.ensure_rasio_table(conn)

    try:
        scrape_display, _ = ex.get_scrape_timestamps(conn, db_file)
        tot_row = conn.execute(
            """
            SELECT
                COUNT(DISTINCT instansi) AS n_inst,
                COUNT(*) AS n_paket,
                COALESCE(SUM(jumlah), 0) AS n_kuota
            FROM formasi
            WHERE active = 1 AND UPPER(jenis_pengadaan) = 'CPNS'
            """
        ).fetchone()
        rasio_cnt = conn.execute("SELECT COUNT(*) AS n FROM rasio_pelamar").fetchone()["n"]

        print("==============================================================================")
        print(f"RINGKASAN CEPAT CPNS 2026  |  Data Scrape BKN: {scrape_display}")
        print(
            f"Total Nasional di DB       : {tot_row['n_inst']:,} Instansi | "
            f"{tot_row['n_paket']:,} Paket | {tot_row['n_kuota']:,} Kuota | Rasio tersimpan: {rasio_cnt}"
        )
        print("==============================================================================")

        jenis_list = ["UMUM", "LULUSAN TERBAIK"]
        custom_queries = [a.strip() for a in args.prodi if a.strip()]
        if custom_queries:
            for q in custom_queries:
                summarize_track(conn, "CPNS", jenis_list, q.upper(), q, region_mode, args.wilayah)
        else:
            summarize_track(conn, "CPNS", jenis_list, "S-1 SISTEM INFORMASI", "S-1 Sistem Informasi", region_mode, args.wilayah)
            summarize_track(
                conn,
                "CPNS",
                jenis_list,
                "D-III TEKNIK KOMPUTER KONTROL",
                "D-III Teknik Komputer Kontrol",
                region_mode,
                args.wilayah,
            )
    finally:
        conn.close()


if __name__ == "__main__":
    main()
