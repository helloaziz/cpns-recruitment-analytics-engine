#!/usr/bin/env python3
"""Unit test suite untuk modul Decision Science & Analitik Lanjutan CPNS 2026."""

import json
import sqlite3
import sys
import unittest
from unittest.mock import patch
from pathlib import Path

from openpyxl import Workbook

ROOT_DIR = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = ROOT_DIR / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import advanced_analytics as aa
import export_excel as ee


class TestAdvancedAnalytics(unittest.TestCase):
    def setUp(self):
        self.helpers = {
            "classify_syarat_flags": ee.classify_syarat_flags,
            "extract_syarat_keywords": ee.extract_syarat_keywords,
            "extract_ipk_minimal": ee.extract_ipk_minimal,
            "extract_ikatan_dinas": ee.extract_ikatan_dinas,
            "extract_struktur_skb": ee.extract_struktur_skb,
            "add_sheet_nav_bar": ee.add_sheet_nav_bar,
        }

    def test_filter_alami_100_scoring(self):
        syarat_payload = json.dumps([
            {"uraian": "Memiliki sertifikat TOEFL minimal 500", "nama": "TOEFL 500", "syarat": "TOEFL minimal 500", "keterangan": "TOEFL 500"},
            {"uraian": "Program studi terakreditasi Unggul", "nama": "Akreditasi Unggul", "syarat": "Akreditasi Unggul", "keterangan": "Akreditasi Unggul"},
            {"uraian": "IPK minimal 3,30", "nama": "IPK 3.30", "syarat": "IPK minimal 3.30", "keterangan": "IPK 3.30"},
            {"uraian": "Memiliki sertifikat kompetensi keahlian", "nama": "Sertifikat Kompetensi", "syarat": "Sertifikat kompetensi", "keterangan": "Sertifikat kompetensi"},
        ])
        strict_item = {
            "syarat_json": syarat_payload,
            "jobdesc": "IPK minimal 3,30 dan usia maksimal 30 tahun",
            "butuh_str": 0,
            "usia_max": 30,
        }
        score_hi, cat_hi = aa.compute_filter_alami_100(strict_item, self.helpers)
        self.assertEqual(score_hi, 100)
        self.assertEqual(cat_hi, "BENTENG TINGGI")

        open_item = {
            "syarat_json": '["Warga Negara Indonesia", "Sehat jasmani dan rohani"]',
            "jobdesc": "Melaksanakan tugas teknis operasional",
            "butuh_str": 0,
            "usia_max": 35,
        }
        score_lo, cat_lo = aa.compute_filter_alami_100(open_item, self.helpers)
        self.assertEqual(score_lo, 0)
        self.assertEqual(cat_lo, "TERBUKA UMUM")

    def test_pareto_frontier_dominance(self):
        items = [
            {"_gaji_tengah": 12000000, "_est_rasio_skb_riil": 1.5},  # Pareto Optimal
            {"_gaji_tengah": 9500000, "_est_rasio_skb_riil": 0.8},   # Pareto Optimal (lebih longgar)
            {"_gaji_tengah": 10000000, "_est_rasio_skb_riil": 2.5},  # Terdominasi oleh item #1
            {"_gaji_tengah": 11000000, "_est_rasio_skb_riil": None}, # Non-IG BKN
        ]
        aa.compute_pareto_frontier(items)
        self.assertEqual(items[0]["_pareto_status"], "PARETO OPTIMAL")
        self.assertEqual(items[1]["_pareto_status"], "PARETO OPTIMAL")
        self.assertEqual(items[2]["_pareto_status"], "TERDOMINASI")
        self.assertEqual(items[3]["_pareto_status"], "NON-IG BKN")

    def test_velocity_p10_p50_p90_and_sleeping_giant(self):
        import ig_bkn_stats as ig

        conn = sqlite3.connect(":memory:")
        conn.row_factory = sqlite3.Row
        conn.execute(
            """
            CREATE TABLE formasi (
                instansi TEXT,
                jumlah INTEGER,
                nama_pendidikan TEXT,
                active INTEGER,
                jenis_pengadaan TEXT
            )
            """
        )
        conn.execute(
            "INSERT INTO formasi VALUES (?, ?, ?, 1, 'CPNS')",
            ("Badan Siber dan Sandi Negara", 200, "S-1 Sistem Informasi"),
        )
        mock_stats = [("Badan Siber dan Sandi Negara", 19605, 3344)]
        with patch.object(ig, "IG_BKN_UPDATED_AT", "11 Desember 2026 Pukul 12.30 WIB"),              patch.object(ig, "IG_BKN_INSTANSI_STATS", mock_stats):
            records, _, _ = aa.build_velocity_records(conn, "CPNS")
        conn.close()

        self.assertTrue(len(records) > 0)
        bssn_rec = next((r for r in records if r["instansi"] == "Badan Siber dan Sandi Negara"), None)
        self.assertIsNotNone(bssn_rec)
        self.assertLessEqual(bssn_rec["proj_p10"], bssn_rec["proj_p50"])
        self.assertLessEqual(bssn_rec["proj_p50"], bssn_rec["proj_p90"])
        self.assertIn("SLEEPING GIANT", bssn_rec["sg_status"])

    def test_exact_unit_limpahan_pasal40(self):
        conn = sqlite3.connect(":memory:")
        conn.row_factory = sqlite3.Row
        conn.execute(
            """
            CREATE TABLE formasi (
                instansi TEXT,
                nama_jabatan TEXT,
                lokasi TEXT,
                nama_pendidikan TEXT,
                jenis_formasi TEXT,
                jumlah INTEGER,
                active INTEGER,
                jenis_pengadaan TEXT
            )
            """
        )
        conn.executemany(
            "INSERT INTO formasi VALUES (?, ?, ?, ?, ?, ?, 1, 'CPNS')",
            [
                ("Kementerian Keuangan", "Pranata Komputer Ahli Pertama", "Biro Manajemen BMN", "S-1 Sistem Informasi", "UMUM", 3),
                ("Kementerian Keuangan", "Pranata Komputer Ahli Pertama", "Biro Manajemen BMN", "S-1 Sistem Informasi", "LULUSAN TERBAIK", 2),
                ("Kementerian Keuangan", "Pranata Komputer Ahli Pertama", "Kanwil Jatim", "S-1 Sistem Informasi", "UMUM", 4),
            ],
        )
        ranked = [
            {
                "instansi": "Kementerian Keuangan",
                "nama_jabatan": "Pranata Komputer Ahli Pertama",
                "lokasi": "Biro Manajemen BMN",
                "nama_pendidikan": "S-1 Sistem Informasi",
            },
            {
                "instansi": "Kementerian Keuangan",
                "nama_jabatan": "Pranata Komputer Ahli Pertama",
                "lokasi": "Kanwil Jatim",
                "nama_pendidikan": "S-1 Sistem Informasi",
            },
        ]
        lmap, opt_rows = aa.compute_exact_unit_limpahan_map(conn, "CPNS", ranked)
        conn.close()

        self.assertEqual(
            lmap[("Kementerian Keuangan", "Pranata Komputer Ahli Pertama", "Biro Manajemen BMN", "S-1 Sistem Informasi")],
            "+2 Kursi Khusus",
        )
        self.assertEqual(
            lmap[("Kementerian Keuangan", "Pranata Komputer Ahli Pertama", "Kanwil Jatim", "S-1 Sistem Informasi")],
            "-",
        )
        self.assertEqual(opt_rows[0]["khusus"], 2)


if __name__ == "__main__":
    unittest.main()
