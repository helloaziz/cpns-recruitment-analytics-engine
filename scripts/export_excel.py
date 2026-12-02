#!/usr/bin/env python3
"""Ekspor interaktif data formasi CPNS SQLite ke Excel (.xlsx) dengan Dashboard, Tab Master, Ekstraksi Wilayah, IPK & Tautan Pengumuman."""

import argparse
import difflib
import html
import json
import re
import sqlite3
from collections import defaultdict
from datetime import datetime, timedelta, timezone
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

WIB = timezone(timedelta(hours=7))

JENJANG_PREFIX_MAP = [
    (r"\bsma\s*/\s*smk\b|\bsma\b|\bsmk\b|\bslta\b", "slta"),
    (r"\bd\s*-?\s*iii\b|\bd3\b|\bdiploma\s+iii\b", "d-iii"),
    (r"\bd\s*-?\s*iv\b|\bd4\b|\bdiploma\s+iv\b", "d-iv"),
    (r"\bd\s*-?\s*ii\b(?![i0-9])|\bd2\b|\bdiploma\s+ii\b(?![i0-9])", "d-ii"),
    (r"\bd\s*-?\s*i\b(?![iv0-9])|\bd1\b|\bdiploma\s+i\b(?![iv0-9])", "d-i"),
    (r"\bs\s*-?\s*1\b|\bs1\b|\bsarjana\b", "s-1"),
    (r"\bs\s*-?\s*2\b|\bs2\b|\bmagister\b", "s-2"),
    (r"\bs\s*-?\s*3\b|\bs3\b|\bdoktor\b", "s-3"),
]

STRATA_PATTERNS = [
    ("D-III", re.compile(r"^d-iii\b")),
    ("D-IV", re.compile(r"^d-iv\b")),
    ("D-II", re.compile(r"^d-ii\b")),
    ("D-I", re.compile(r"^d-i\b")),
    ("S-1", re.compile(r"^s-1\b")),
    ("S-2", re.compile(r"^s-2\b")),
    ("S-3", re.compile(r"^s-3\b")),
    ("SLTA", re.compile(r"^slta\b")),
]

ALLOWED_STRATA_GROUPS = {
    "SLTA": {"SLTA"},
    "D-I": {"D-I"},
    "D-II": {"D-II"},
    "D-III": {"D-III"},
    "D-IV": {"D-IV", "S-1"},
    "S-1": {"S-1", "D-IV"},
    "S-2": {"S-2"},
    "S-3": {"S-3"},
}

JENIS_FORMASI_ALIAS = {
    "cumlaude": "LULUSAN TERBAIK",
    "cum laude": "LULUSAN TERBAIK",
    "disabilitas": "PENYANDANG DISABILITAS",
}

PROVINCE_RULES = [
    ("Papua Barat Daya", [r"\bpapua barat daya\b"]),
    ("Papua Pegunungan", [r"\bpapua pegunungan\b"]),
    ("Papua Tengah", [r"\bpapua tengah\b"]),
    ("Papua Selatan", [r"\bpapua selatan\b"]),
    ("Papua Barat", [r"\bpapua barat\b"]),
    ("Papua", [r"\bpapua\b"]),
    ("Kepulauan Bangka Belitung", [r"\bkepulauan bangka belitung\b", r"\bbangka belitung\b", r"\bbabel\b"]),
    ("Kepulauan Riau", [r"\bkepulauan riau\b", r"\bkepri\b"]),
    ("DI Yogyakarta", [r"\bdaerah istimewa yogyakarta\b", r"\bdi yogyakarta\b", r"\bdiy\b", r"\byogyakarta\b"]),
    ("DKI Jakarta", [r"\bdki jakarta\b", r"\bpolda metro jaya\b", r"\bjakarta pusat\b", r"\bjakarta utara\b", r"\bjakarta barat\b", r"\bjakarta selatan\b", r"\bjakarta timur\b", r"\bkepulauan seribu\b"]),
    ("Nusa Tenggara Barat", [r"\bnusa tenggara barat\b", r"\bntb\b"]),
    ("Nusa Tenggara Timur", [r"\bnusa tenggara timur\b", r"\bntt\b"]),
    ("Kalimantan Utara", [r"\bkalimantan utara\b", r"\bkaltara\b"]),
    ("Kalimantan Timur", [r"\bkalimantan timur\b", r"\bkaltim\b"]),
    ("Kalimantan Selatan", [r"\bkalimantan selatan\b", r"\bkalsel\b"]),
    ("Kalimantan Tengah", [r"\bkalimantan tengah\b", r"\bkalteng\b"]),
    ("Kalimantan Barat", [r"\bkalimantan barat\b", r"\bkalbar\b"]),
    ("Sulawesi Utara", [r"\bsulawesi utara\b", r"\bsulut\b"]),
    ("Sulawesi Tengah", [r"\bsulawesi tengah\b", r"\bsulteng\b"]),
    ("Sulawesi Selatan", [r"\bsulawesi selatan\b", r"\bsulsel\b"]),
    ("Sulawesi Tenggara", [r"\bsulawesi tenggara\b", r"\bsultra\b"]),
    ("Sulawesi Barat", [r"\bsulawesi barat\b", r"\bsulbar\b"]),
    ("Sumatera Utara", [r"\bsumat[e]?ra utara\b", r"\bsumut\b"]),
    ("Sumatera Barat", [r"\bsumat[e]?ra barat\b", r"\bsumbar\b"]),
    ("Sumatera Selatan", [r"\bsumat[e]?ra selatan\b", r"\bsumsel\b"]),
    ("Maluku Utara", [r"\bmaluku utara\b", r"\bmalut\b"]),
    ("Maluku", [r"\bmaluku\b"]),
    ("Jawa Barat", [r"\bjawa barat\b", r"\bjabar\b"]),
    ("Jawa Tengah", [r"\bjawa tengah\b", r"\bjateng\b"]),
    ("Jawa Timur", [r"\bjawa timur\b", r"\bjatim\b"]),
    ("Banten", [r"\bbanten\b"]),
    ("Bali", [r"\bbali\b"]),
    ("Aceh", [r"\baceh\b"]),
    ("Riau", [r"\briau\b"]),
    ("Jambi", [r"\bjambi\b"]),
    ("Bengkulu", [r"\bbengkulu\b"]),
    ("Lampung", [r"\blampung\b"]),
    ("Gorontalo", [r"\bgorontalo\b"]),
]

CITY_TO_PROVINCE = {
    "banda aceh": "Aceh", "sabang": "Aceh", "lhokseumawe": "Aceh", "langsa": "Aceh",
    "subulussalam": "Aceh", "pidie": "Aceh", "bireuen": "Aceh", "simeulue": "Aceh",
    "gayo lues": "Aceh", "takengon": "Aceh", "meulaboh": "Aceh", "tapaktuan": "Aceh",
    "medan": "Sumatera Utara", "binjai": "Sumatera Utara", "tebing tinggi": "Sumatera Utara",
    "pematangsiantar": "Sumatera Utara", "pematang siantar": "Sumatera Utara",
    "tanjungbalai": "Sumatera Utara", "tanjung balai": "Sumatera Utara",
    "sibolga": "Sumatera Utara", "padangsidimpuan": "Sumatera Utara",
    "padang sidempuan": "Sumatera Utara", "gunungsitoli": "Sumatera Utara",
    "deli serdang": "Sumatera Utara", "langkat": "Sumatera Utara", "karo": "Sumatera Utara",
    "simalungun": "Sumatera Utara", "asahan": "Sumatera Utara", "labuhanbatu": "Sumatera Utara",
    "tapanuli": "Sumatera Utara", "nias": "Sumatera Utara", "mandailing natal": "Sumatera Utara",
    "padang": "Sumatera Barat", "bukittinggi": "Sumatera Barat", "payakumbuh": "Sumatera Barat",
    "pariaman": "Sumatera Barat", "solok": "Sumatera Barat", "sawahlunto": "Sumatera Barat",
    "padang panjang": "Sumatera Barat", "tanah datar": "Sumatera Barat",
    "lima puluh kota": "Sumatera Barat", "pasaman": "Sumatera Barat", "mentawai": "Sumatera Barat",
    "pekanbaru": "Riau", "dumai": "Riau", "kampar": "Riau", "bengkalis": "Riau",
    "siak": "Riau", "rokan hulu": "Riau", "rokan hilir": "Riau",
    "indragiri hulu": "Riau", "indragiri hilir": "Riau", "pelalawan": "Riau",
    "kuantan singingi": "Riau", "kepulauan meranti": "Riau",
    "batam": "Kepulauan Riau", "tanjungpinang": "Kepulauan Riau", "tanjung pinang": "Kepulauan Riau",
    "bintan": "Kepulauan Riau", "karimun": "Kepulauan Riau", "natuna": "Kepulauan Riau",
    "lingga": "Kepulauan Riau", "anambas": "Kepulauan Riau",
    "sungai penuh": "Jambi", "muaro jambi": "Jambi", "batanghari": "Jambi",
    "tanjung jabung": "Jambi", "bungo": "Jambi", "tebo": "Jambi", "merangin": "Jambi",
    "sarolangun": "Jambi", "kerinci": "Jambi",
    "palembang": "Sumatera Selatan", "lubuklinggau": "Sumatera Selatan", "lubuk linggau": "Sumatera Selatan",
    "pagar alam": "Sumatera Selatan", "prabumulih": "Sumatera Selatan", "banyuasin": "Sumatera Selatan",
    "musi banyuasin": "Sumatera Selatan", "musi rawas": "Sumatera Selatan",
    "ogan komering": "Sumatera Selatan", "ogan ilir": "Sumatera Selatan",
    "muara enim": "Sumatera Selatan", "lahat": "Sumatera Selatan", "empat lawang": "Sumatera Selatan",
    "pangkalpinang": "Kepulauan Bangka Belitung", "pangkal pinang": "Kepulauan Bangka Belitung",
    "bangka": "Kepulauan Bangka Belitung", "belitung": "Kepulauan Bangka Belitung",
    "curup": "Bengkulu", "rejang lebong": "Bengkulu", "kepahiang": "Bengkulu",
    "lebong": "Bengkulu", "mukomuko": "Bengkulu", "seluma": "Bengkulu", "kaur": "Bengkulu",
    "bandar lampung": "Lampung", "metro": "Lampung", "tanggamus": "Lampung",
    "pesawaran": "Lampung", "pringsewu": "Lampung", "tulang bawang": "Lampung",
    "mesuji": "Lampung", "way kanan": "Lampung", "kalianda": "Lampung", "kotabumi": "Lampung",
    "serang": "Banten", "tangerang": "Banten", "cilegon": "Banten",
    "lebak": "Banten", "pandeglang": "Banten", "rangkasbitung": "Banten",
    "bandung": "Jawa Barat", "bekasi": "Jawa Barat", "bogor": "Jawa Barat", "depok": "Jawa Barat",
    "cirebon": "Jawa Barat", "sukabumi": "Jawa Barat", "tasikmalaya": "Jawa Barat",
    "garut": "Jawa Barat", "karawang": "Jawa Barat", "subang": "Jawa Barat",
    "purwakarta": "Jawa Barat", "indramayu": "Jawa Barat", "majalengka": "Jawa Barat",
    "kuningan": "Jawa Barat", "sumedang": "Jawa Barat", "ciamis": "Jawa Barat",
    "cianjur": "Jawa Barat", "cimahi": "Jawa Barat", "pangandaran": "Jawa Barat",
    "cibinong": "Jawa Barat", "cikarang": "Jawa Barat", "soreang": "Jawa Barat",
    "semarang": "Jawa Tengah", "surakarta": "Jawa Tengah", "solo": "Jawa Tengah",
    "magelang": "Jawa Tengah", "pekalongan": "Jawa Tengah", "tegal": "Jawa Tengah",
    "salatiga": "Jawa Tengah", "banyumas": "Jawa Tengah", "purwokerto": "Jawa Tengah",
    "cilacap": "Jawa Tengah", "brebes": "Jawa Tengah", "pemalang": "Jawa Tengah",
    "batang": "Jawa Tengah", "kendal": "Jawa Tengah", "demak": "Jawa Tengah",
    "kudus": "Jawa Tengah", "jepara": "Jawa Tengah", "pati": "Jawa Tengah",
    "rembang": "Jawa Tengah", "blora": "Jawa Tengah", "grobogan": "Jawa Tengah",
    "sragen": "Jawa Tengah", "karanganyar": "Jawa Tengah", "wonogiri": "Jawa Tengah",
    "sukoharjo": "Jawa Tengah", "klaten": "Jawa Tengah", "boyolali": "Jawa Tengah",
    "temanggung": "Jawa Tengah", "wonosobo": "Jawa Tengah", "purworejo": "Jawa Tengah",
    "kebumen": "Jawa Tengah", "banjarnegara": "Jawa Tengah", "purbalingga": "Jawa Tengah",
    "ungaran": "Jawa Tengah", "slawi": "Jawa Tengah", "purwodadi": "Jawa Tengah",
    "sleman": "DI Yogyakarta", "bantul": "DI Yogyakarta", "gunungkidul": "DI Yogyakarta",
    "gunung kidul": "DI Yogyakarta", "kulon progo": "DI Yogyakarta", "kulonprogo": "DI Yogyakarta",
    "wonosari": "DI Yogyakarta", "wates": "DI Yogyakarta",
    "surabaya": "Jawa Timur", "malang": "Jawa Timur", "madiun": "Jawa Timur",
    "kediri": "Jawa Timur", "blitar": "Jawa Timur", "mojokerto": "Jawa Timur",
    "pasuruan": "Jawa Timur", "probolinggo": "Jawa Timur", "sidoarjo": "Jawa Timur",
    "gresik": "Jawa Timur", "lamongan": "Jawa Timur", "tuban": "Jawa Timur",
    "bojonegoro": "Jawa Timur", "ngawi": "Jawa Timur", "magetan": "Jawa Timur",
    "ponorogo": "Jawa Timur", "pacitan": "Jawa Timur", "trenggalek": "Jawa Timur",
    "tulungagung": "Jawa Timur", "nganjuk": "Jawa Timur", "jombang": "Jawa Timur",
    "lumajang": "Jawa Timur", "jember": "Jawa Timur", "banyuwangi": "Jawa Timur",
    "bondowoso": "Jawa Timur", "situbondo": "Jawa Timur", "bangkalan": "Jawa Timur",
    "sampang": "Jawa Timur", "pamekasan": "Jawa Timur", "sumenep": "Jawa Timur",
    "kepanjen": "Jawa Timur", "caruban": "Jawa Timur", "kraksaan": "Jawa Timur",
    "denpasar": "Bali", "badung": "Bali", "gianyar": "Bali", "tabanan": "Bali",
    "klungkung": "Bali", "bangli": "Bali", "karangasem": "Bali", "buleleng": "Bali",
    "jembrana": "Bali", "singaraja": "Bali", "negara": "Bali", "semarapura": "Bali",
    "mataram": "Nusa Tenggara Barat", "bima": "Nusa Tenggara Barat", "lombok": "Nusa Tenggara Barat",
    "sumbawa": "Nusa Tenggara Barat", "dompu": "Nusa Tenggara Barat", "praya": "Nusa Tenggara Barat",
    "kupang": "Nusa Tenggara Timur", "ende": "Nusa Tenggara Timur", "maumere": "Nusa Tenggara Timur",
    "sikka": "Nusa Tenggara Timur", "flores": "Nusa Tenggara Timur", "manggarai": "Nusa Tenggara Timur",
    "ngada": "Nusa Tenggara Timur", "nagekeo": "Nusa Tenggara Timur", "lembata": "Nusa Tenggara Timur",
    "alor": "Nusa Tenggara Timur", "belu": "Nusa Tenggara Timur", "atambua": "Nusa Tenggara Timur",
    "sumba": "Nusa Tenggara Timur", "rote ndao": "Nusa Tenggara Timur", "labuan bajo": "Nusa Tenggara Timur",
    "pontianak": "Kalimantan Barat", "singkawang": "Kalimantan Barat", "sambas": "Kalimantan Barat",
    "mempawah": "Kalimantan Barat", "sanggau": "Kalimantan Barat", "ketapang": "Kalimantan Barat",
    "sintang": "Kalimantan Barat", "kapuas hulu": "Kalimantan Barat", "bengkayang": "Kalimantan Barat",
    "landak": "Kalimantan Barat", "sekadau": "Kalimantan Barat", "melawi": "Kalimantan Barat",
    "kubu raya": "Kalimantan Barat", "putussibau": "Kalimantan Barat",
    "palangkaraya": "Kalimantan Tengah", "palangka raya": "Kalimantan Tengah",
    "kotawaringin": "Kalimantan Tengah", "sampit": "Kalimantan Tengah", "pangkalan bun": "Kalimantan Tengah",
    "katingan": "Kalimantan Tengah", "seruyan": "Kalimantan Tengah", "sukamara": "Kalimantan Tengah",
    "lamandau": "Kalimantan Tengah", "gunung mas": "Kalimantan Tengah", "pulang pisau": "Kalimantan Tengah",
    "murung raya": "Kalimantan Tengah", "muara teweh": "Kalimantan Tengah", "buntok": "Kalimantan Tengah",
    "banjarmasin": "Kalimantan Selatan", "banjarbaru": "Kalimantan Selatan",
    "martapura": "Kalimantan Selatan", "tanah laut": "Kalimantan Selatan", "pelaihari": "Kalimantan Selatan",
    "kotabaru": "Kalimantan Selatan", "barito kuala": "Kalimantan Selatan", "marabahan": "Kalimantan Selatan",
    "tapin": "Kalimantan Selatan", "rantau": "Kalimantan Selatan", "hulu sungai": "Kalimantan Selatan",
    "kandangan": "Kalimantan Selatan", "barabai": "Kalimantan Selatan", "amuntai": "Kalimantan Selatan",
    "tabalong": "Kalimantan Selatan", "tanjung": "Kalimantan Selatan", "tanah bumbu": "Kalimantan Selatan",
    "batulicin": "Kalimantan Selatan", "balangan": "Kalimantan Selatan",
    "samarinda": "Kalimantan Timur", "balikpapan": "Kalimantan Timur", "bontang": "Kalimantan Timur",
    "kutai kartanegara": "Kalimantan Timur", "tenggarong": "Kalimantan Timur",
    "kutai timur": "Kalimantan Timur", "sangatta": "Kalimantan Timur",
    "kutai barat": "Kalimantan Timur", "sendawar": "Kalimantan Timur",
    "berau": "Kalimantan Timur", "tanjung redeb": "Kalimantan Timur",
    "paser": "Kalimantan Timur", "tanah grogot": "Kalimantan Timur",
    "penajam paser utara": "Kalimantan Timur", "mahakam ulu": "Kalimantan Timur",
    "tarakan": "Kalimantan Utara", "tanjung selor": "Kalimantan Utara", "bulungan": "Kalimantan Utara",
    "malinau": "Kalimantan Utara", "nunukan": "Kalimantan Utara", "tana tidung": "Kalimantan Utara",
    "manado": "Sulawesi Utara", "bitung": "Sulawesi Utara", "tomohon": "Sulawesi Utara",
    "kotamobagu": "Sulawesi Utara", "minahasa": "Sulawesi Utara", "bolaang mongondow": "Sulawesi Utara",
    "sangihe": "Sulawesi Utara", "tahuna": "Sulawesi Utara", "talaud": "Sulawesi Utara",
    "palu": "Sulawesi Tengah", "donggala": "Sulawesi Tengah", "poso": "Sulawesi Tengah",
    "tolitoli": "Sulawesi Tengah", "buol": "Sulawesi Tengah", "parigi moutong": "Sulawesi Tengah",
    "tojo una-una": "Sulawesi Tengah", "sigi": "Sulawesi Tengah", "banggai": "Sulawesi Tengah",
    "luwuk": "Sulawesi Tengah", "morowali": "Sulawesi Tengah",
    "makassar": "Sulawesi Selatan", "parepare": "Sulawesi Selatan", "palopo": "Sulawesi Selatan",
    "gowa": "Sulawesi Selatan", "sungguminasa": "Sulawesi Selatan", "maros": "Sulawesi Selatan",
    "pangkep": "Sulawesi Selatan", "barru": "Sulawesi Selatan", "bone": "Sulawesi Selatan",
    "watampone": "Sulawesi Selatan", "soppeng": "Sulawesi Selatan", "wajo": "Sulawesi Selatan",
    "sengkang": "Sulawesi Selatan", "sidrap": "Sulawesi Selatan", "pinrang": "Sulawesi Selatan",
    "enrekang": "Sulawesi Selatan", "luwu": "Sulawesi Selatan", "belopa": "Sulawesi Selatan",
    "masamba": "Sulawesi Selatan", "malili": "Sulawesi Selatan", "tana toraja": "Sulawesi Selatan",
    "makale": "Sulawesi Selatan", "toraja utara": "Sulawesi Selatan", "rantepao": "Sulawesi Selatan",
    "bulukumba": "Sulawesi Selatan", "bantaeng": "Sulawesi Selatan", "jeneponto": "Sulawesi Selatan",
    "takalar": "Sulawesi Selatan", "selayar": "Sulawesi Selatan", "sinjai": "Sulawesi Selatan",
    "kendari": "Sulawesi Tenggara", "baubau": "Sulawesi Tenggara", "bau-bau": "Sulawesi Tenggara",
    "konawe": "Sulawesi Tenggara", "unaaha": "Sulawesi Tenggara", "kolaka": "Sulawesi Tenggara",
    "muna": "Sulawesi Tenggara", "raha": "Sulawesi Tenggara", "buton": "Sulawesi Tenggara",
    "wakatobi": "Sulawesi Tenggara", "bombana": "Sulawesi Tenggara",
    "mamuju": "Sulawesi Barat", "majene": "Sulawesi Barat", "polewali mandar": "Sulawesi Barat",
    "mamasa": "Sulawesi Barat", "pasangkayu": "Sulawesi Barat",
    "ambon": "Maluku", "tual": "Maluku", "masohi": "Maluku", "buru": "Maluku",
    "kepulauan aru": "Maluku", "dobo": "Maluku", "tanimbar": "Maluku", "saumlaki": "Maluku",
    "ternate": "Maluku Utara", "tidore": "Maluku Utara", "sofifi": "Maluku Utara",
    "halmahera": "Maluku Utara", "morotai": "Maluku Utara", "tobelo": "Maluku Utara",
    "jayapura": "Papua", "biak": "Papua", "yapen": "Papua", "serui": "Papua",
    "nabire": "Papua Tengah", "mimika": "Papua Tengah", "timika": "Papua Tengah",
    "paniai": "Papua Tengah", "deiyai": "Papua Tengah", "dogiyai": "Papua Tengah", "intan jaya": "Papua Tengah",
    "merauke": "Papua Selatan", "boven digoel": "Papua Selatan", "mappi": "Papua Selatan", "asmat": "Papua Selatan",
    "jayawijaya": "Papua Pegunungan", "wamena": "Papua Pegunungan", "pegunungan bintang": "Papua Pegunungan",
    "yahukimo": "Papua Pegunungan", "tolikara": "Papua Pegunungan",
    "manokwari": "Papua Barat", "fakfak": "Papua Barat", "kaimana": "Papua Barat",
    "teluk bintuni": "Papua Barat", "teluk wondama": "Papua Barat",
    "sorong": "Papua Barat Daya", "raja ampat": "Papua Barat Daya", "tambrauw": "Papua Barat Daya", "maybrat": "Papua Barat Daya",
}

COMPILED_PROVINCE_RULES = [
    (prov, [re.compile(pat) for pat in pats]) for prov, pats in PROVINCE_RULES
]
COMPILED_CITY_RULES = [
    (re.compile(rf"\b{re.escape(city)}\b"), prov)
    for city, prov in sorted(CITY_TO_PROVINCE.items(), key=lambda x: -len(x[0]))
]

PROVINCE_TO_PULAU = {
    "Aceh": "Sumatera",
    "Sumatera Utara": "Sumatera",
    "Sumatera Barat": "Sumatera",
    "Riau": "Sumatera",
    "Kepulauan Riau": "Sumatera",
    "Jambi": "Sumatera",
    "Sumatera Selatan": "Sumatera",
    "Kepulauan Bangka Belitung": "Sumatera",
    "Bengkulu": "Sumatera",
    "Lampung": "Sumatera",
    "DKI Jakarta": "Jawa",
    "Jawa Barat": "Jawa",
    "Jawa Tengah": "Jawa",
    "DI Yogyakarta": "Jawa",
    "Jawa Timur": "Jawa",
    "Banten": "Jawa",
    "Bali": "Bali & Nusa Tenggara",
    "Nusa Tenggara Barat": "Bali & Nusa Tenggara",
    "Nusa Tenggara Timur": "Bali & Nusa Tenggara",
    "Kalimantan Barat": "Kalimantan",
    "Kalimantan Tengah": "Kalimantan",
    "Kalimantan Selatan": "Kalimantan",
    "Kalimantan Timur": "Kalimantan",
    "Kalimantan Utara": "Kalimantan",
    "Sulawesi Utara": "Sulawesi",
    "Gorontalo": "Sulawesi",
    "Sulawesi Tengah": "Sulawesi",
    "Sulawesi Barat": "Sulawesi",
    "Sulawesi Selatan": "Sulawesi",
    "Sulawesi Tenggara": "Sulawesi",
    "Maluku": "Maluku",
    "Maluku Utara": "Maluku",
    "Papua": "Papua",
    "Papua Barat": "Papua",
    "Papua Barat Daya": "Papua",
    "Papua Tengah": "Papua",
    "Papua Pegunungan": "Papua",
    "Papua Selatan": "Papua",
}

PULAU_ALIASES = {
    "jawa": "Jawa",
    "pulau jawa": "Jawa",
    "sumatera": "Sumatera",
    "sumatra": "Sumatera",
    "pulau sumatera": "Sumatera",
    "pulau sumatra": "Sumatera",
    "kalimantan": "Kalimantan",
    "pulau kalimantan": "Kalimantan",
    "sulawesi": "Sulawesi",
    "pulau sulawesi": "Sulawesi",
    "bali": "Bali & Nusa Tenggara",
    "nusa tenggara": "Bali & Nusa Tenggara",
    "bali & nusa tenggara": "Bali & Nusa Tenggara",
    "bali dan nusa tenggara": "Bali & Nusa Tenggara",
    "ntb": "Bali & Nusa Tenggara",
    "ntt": "Bali & Nusa Tenggara",
    "maluku": "Maluku",
    "kepulauan maluku": "Maluku",
    "papua": "Papua",
    "pulau papua": "Papua",
}

PROV_ALIASES = {
    "jatim": "Jawa Timur",
    "jabar": "Jawa Barat",
    "jateng": "Jawa Tengah",
    "jogja": "DI Yogyakarta",
    "yogyakarta": "DI Yogyakarta",
    "diy": "DI Yogyakarta",
    "jakarta": "DKI Jakarta",
    "dki": "DKI Jakarta",
    "sumut": "Sumatera Utara",
    "sumbar": "Sumatera Barat",
    "sumsel": "Sumatera Selatan",
    "kepri": "Kepulauan Riau",
    "babel": "Kepulauan Bangka Belitung",
    "kalbar": "Kalimantan Barat",
    "kalteng": "Kalimantan Tengah",
    "kalsel": "Kalimantan Selatan",
    "kaltim": "Kalimantan Timur",
    "kaltara": "Kalimantan Utara",
    "sulut": "Sulawesi Utara",
    "sulteng": "Sulawesi Tengah",
    "sulbar": "Sulawesi Barat",
    "sulsel": "Sulawesi Selatan",
    "sultra": "Sulawesi Tenggara",
    "malut": "Maluku Utara",
}

MADIUN_RAYA_RX = re.compile(r"\b(madiun|magetan|ngawi|ponorogo|pacitan)\b", re.IGNORECASE)

INSTANSI_PORTAL_URLS = [
    ("badan pusat statistik", "https://casn.bps.go.id"),
    ("kependudukan dan pembangunan keluarga", "https://casn.bkkbn.go.id"),
    ("kependudukan dan keluarga berencana", "https://casn.bkkbn.go.id"),
    ("kementerian keuangan", "https://rekrutmen.kemenkeu.go.id"),
    ("kementerian luar negeri", "https://e-casn.kemlu.go.id"),
    ("kementerian pertanian", "https://casn.pertanian.go.id"),
    ("badan gizi nasional", "https://bgn.go.id"),
    ("mahkamah agung", "https://rekrutmen.mahkamahagung.go.id"),
    ("kejaksaan", "https://biropeg.kejaksaan.go.id"),
    ("kementerian hak asasi manusia", "https://casn.kemenham.go.id"),
    ("kementerian hukum", "https://casn.kemenkum.go.id"),
    ("kementerian kehutanan", "https://casn.kehutanan.go.id"),
    ("kelautan dan perikanan", "https://ropeg.kkp.go.id"),
    ("kementerian koperasi", "https://www.kop.go.id"),
    ("kepolisian negara", "https://cpns.polri.go.id"),
    ("badan pemeriksa keuangan", "https://rekrutmen.bpk.go.id"),
    ("pengawasan keuangan dan pembangunan", "https://www.bpkp.go.id"),
    ("siber dan sandi negara", "https://www.bssn.go.id"),
    ("kementerian kesehatan", "https://casn.kemkes.go.id"),
    ("kementerian agama", "https://casn.kemenag.go.id"),
    ("kementerian perhubungan", "https://cpns.dephub.go.id"),
    ("komunikasi dan digital", "https://casn.komdigi.go.id"),
    ("kementerian perindustrian", "https://rekrutmen.kemenperin.go.id"),
    ("kementerian perdagangan", "https://rekrutmen.kemendag.go.id"),
    ("kementerian ketenagakerjaan", "https://kemnaker.go.id"),
    ("kementerian sosial", "https://cpns.kemensos.go.id"),
    ("agraria dan tata ruang", "https://www.atrbpn.go.id"),
    ("pekerjaan umum", "https://pu.go.id"),
    ("energi dan sumber daya mineral", "https://casn.esdm.go.id"),
    ("kementerian dalam negeri", "https://infocasn.kemendagri.go.id"),
    ("pendayagunaan aparatur negara", "https://www.menpan.go.id"),
    ("badan kepegawaian negara", "https://www.bkn.go.id"),
    ("badan riset dan inovasi", "https://casn.brin.go.id"),
    ("badan meteorologi", "https://www.bmkg.go.id"),
    ("pengawas obat dan makanan", "https://casn.pom.go.id"),
    ("komisi pemberantasan korupsi", "https://rekrutmen.kpk.go.id"),
    ("komisi pemilihan umum", "https://www.kpu.go.id"),
]


def lookup_instansi_portal_url(instansi_name):
    low = (instansi_name or "").strip().lower()
    if not low:
        return ""
    for kw, portal_url in INSTANSI_PORTAL_URLS:
        if kw in low:
            return portal_url
    return "https://sscasn.bkn.go.id/daftar-formasi/"


REGIONAL_OFFICE_RX = re.compile(
    r"\b(kantor wilayah|kanwil|polda|polres|polsek|kejaksaan tinggi|kejati|"
    r"kejaksaan negeri|kejari|cabang kejaksaan negeri|cabjari|"
    r"pengadilan tinggi|pengadilan negeri|pengadilan agama|pengadilan militer|"
    r"pengadilan tata usaha negara|ptun|bpk perwakilan|bpkp perwakilan|"
    r"kantor pertanahan|kantah|balai besar|balai wilayah|balai pelatihan|"
    r"balai diklat|balai karantina|balai konservasi|bksda|balai taman nasional|"
    r"balai pemasyarakatan|bapas|lembaga pemasyarakatan|lapas|rumah tahanan|rutan|"
    r"kantor imigrasi|kanim|kantor kesyahbandaran|ksop|unit penyelenggara pelabuhan|"
    r"stasiun karantina|loka|sppg|satuan pelayanan pemenuhan gizi)\b"
)

AMBIGUOUS_WILAYAH_RX = re.compile(
    r"\b("
    r"wilayah\s+(?:[ivx]{1,4}|\d{1,2}|kerja|barat|tengah|timur|utara|selatan)|"
    r"regional\s+(?:[ivx]{1,4}|\d{1,2}|barat|tengah|timur|utara|selatan|sumatera|sumatra|jawa|kalimantan|sulawesi|maluku|papua|bali|nusa\s+tenggara)|"
    r"zona\s+(?:[ivx]{1,4}|\d{1,2})|"
    r"(?:korwil|koordinator\s+wilayah)\b"
    r")",
    re.IGNORECASE,
)


def _find_distinct_provinces(low_text):
    matched = []
    for prov_name, rx_list in COMPILED_PROVINCE_RULES:
        if any(rx.search(low_text) for rx in rx_list):
            matched.append(prov_name)
    if len(matched) <= 1:
        return matched
    # Hindari duplikasi nama induk (mis. "Papua" ikut cocok saat "Papua Barat" terdeteksi)
    filtered = []
    for p in matched:
        if p == "Papua" and any(x.startswith("Papua ") for x in matched):
            continue
        if p == "Papua Barat" and "Papua Barat Daya" in matched:
            continue
        if p == "Maluku" and "Maluku Utara" in matched:
            continue
        filtered.append(p)
    return filtered

DATA_START_ROW = 3

INSTANSI_HEADERS = [
    "Jabatan",
    "Kebutuhan",
    "Jumlah Pelamar",
    "Rasio (1 : X)",
    "Rentang Usia",
    "Jenis Formasi",
    "Estimasi Gaji",
    "Lokasi Penempatan",
    "Kualifikasi Pendidikan",
    "Wilayah / Provinsi",
    "Penempatan",
    "Wajib STR",
    "Syarat Khusus Terdeteksi",
    "IPK Minimal",
    "Tautan Pengumuman",
    "Deskripsi Pekerjaan",
    "Persyaratan Administrasi",
]
INSTANSI_COL_WIDTHS = [28, 14, 16, 15, 18, 16, 26, 36, 34, 22, 13, 12, 32, 14, 34, 40, 58]

MASTER_HEADERS = [
    "Instansi",
    "Jabatan",
    "Kebutuhan",
    "Jumlah Pelamar",
    "Rasio (1 : X)",
    "Rentang Usia",
    "Jenis Formasi",
    "Estimasi Gaji",
    "Lokasi Penempatan",
    "Wilayah / Provinsi",
    "Penempatan",
    "Kualifikasi Pendidikan",
    "Wajib STR",
    "Syarat Khusus Terdeteksi",
    "IPK Minimal",
    "Tautan Pengumuman",
    "Deskripsi Pekerjaan",
    "Persyaratan Administrasi",
]
MASTER_COL_WIDTHS = [30, 28, 14, 16, 15, 18, 16, 26, 36, 22, 13, 34, 12, 32, 14, 34, 40, 58]

def clean_bkn_html(raw_text):
    """Bersihkan tag HTML mentah (<br>, <p>, <li>, &nbsp;, dll.) dari teks API BKN."""
    if not raw_text:
        return "-"
    text = str(raw_text)
    text = html.unescape(html.unescape(text))
    text = text.replace("\xa0", " ")
    text = re.sub(r"[\u200b\u200c\u200d\ufeff]", "", text)

    text = re.sub(r"<\s*br\s*/?\s*>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"<\s*li\b[^>]*>", "\n• ", text, flags=re.IGNORECASE)
    text = re.sub(r"<\s*/\s*li\s*>", "", text, flags=re.IGNORECASE)
    text = re.sub(r"<\s*/\s*(?:p|div|tr|h[1-6]|ul|ol)\s*>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"<\s*(?:p|div|tr|h[1-6]|ul|ol)\b[^>]*>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"<\s*(?:td|th)\b[^>]*>", " ", text, flags=re.IGNORECASE)

    text = re.sub(r"<[^>]+>", "", text)

    text = text.replace("\r\n", "\n").replace("\r", "\n")
    cleaned_lines = []
    for line in text.split("\n"):
        line = re.sub(r"[ \t]+", " ", line).strip()
        if line in ("•", "-", "*"):
            continue
        cleaned_lines.append(line)

    result = "\n".join(cleaned_lines)
    result = re.sub(r"\n{3,}", "\n\n", result).strip()
    return result or "-"


def extract_ipk_minimal(syarat_json, jobdesc=""):
    """Ekstrak nilai ambang IPK minimal (rentang 2,00 - 4,00) dari teks persyaratan."""
    texts = []
    if syarat_json:
        try:
            items = json.loads(syarat_json)
            texts = [clean_bkn_html(x.get("nama")) for x in items if isinstance(x, dict)]
        except json.JSONDecodeError:
            texts = [clean_bkn_html(syarat_json)]
    if jobdesc:
        texts.append(clean_bkn_html(jobdesc))

    combined = " \n ".join(texts)
    if not combined.strip():
        return "-"

    found_vals = []
    for m in re.finditer(
        r"(?:\bipk\b|indeks\s+prestasi\s+kumulatif)[^0-9\n]{0,60}?(?<!\d)([23][.,]\d{2}|4[.,]00)(?!\d)",
        combined,
        flags=re.IGNORECASE,
    ):
        raw_num = m.group(1).replace(".", ",")
        try:
            fval = float(raw_num.replace(",", "."))
            if 2.0 <= fval <= 4.0:
                found_vals.append((fval, raw_num))
        except ValueError:
            pass

    if not found_vals:
        return "-"

    unique_sorted = []
    seen = set()
    for _, label in sorted(found_vals, key=lambda x: x[0]):
        if label not in seen:
            seen.add(label)
            unique_sorted.append(label)
    return " / ".join(unique_sorted)


def extract_announcement_urls(syarat_json, jobdesc="", instansi=""):
    """Ekstrak URL pengumuman resmi instansi dari persyaratan/jobdesc atau kamus portal CASN."""
    texts = []
    if syarat_json:
        try:
            items = json.loads(syarat_json)
            texts = [clean_bkn_html(x.get("nama")) for x in items if isinstance(x, dict)]
        except json.JSONDecodeError:
            texts = [clean_bkn_html(syarat_json)]
    if jobdesc:
        texts.append(clean_bkn_html(jobdesc))

    combined = " \n ".join(texts)
    urls = []
    seen = set()
    if combined.strip():
        for m in re.finditer(r"https?://[^\s<>\"'\)\]]+", combined, flags=re.IGNORECASE):
            u = m.group(0).rstrip(".,;:!?)]}>\"'")
            if u and u.lower() not in seen:
                seen.add(u.lower())
                urls.append(u)

        if not urls:
            for m in re.finditer(
                r"\b(?:[a-z0-9-]+\.)+(?:go\.id|ac\.id|or\.id)(?:/[^\s<>\"'\)\],.;!?]*)?",
                combined,
                flags=re.IGNORECASE,
            ):
                dom = m.group(0).rstrip(".,;:!?)]}>\"'")
                full_u = f"https://{dom}"
                if full_u.lower() not in seen:
                    seen.add(full_u.lower())
                    urls.append(full_u)

    if not urls and instansi:
        portal = lookup_instansi_portal_url(instansi)
        if portal:
            urls.append(portal)

    return urls


def extract_wilayah_penempatan(lokasi):
    raw = (lokasi or "").strip()
    if not raw:
        return "DKI Jakarta (Pusat)", "Pusat"

    low = raw.lower()
    is_regional_office = bool(REGIONAL_OFFICE_RX.search(low))
    is_ambiguous_region = bool(AMBIGUOUS_WILAYAH_RX.search(low))
    matched_provs = _find_distinct_provinces(low)

    if is_ambiguous_region or len(matched_provs) >= 2:
        return "Wilayah / Regional (Cek PDF)", "Cek PDF"

    detected_prov = matched_provs[0] if matched_provs else None

    if not detected_prov:
        for city_rx, prov_name in COMPILED_CITY_RULES:
            if city_rx.search(low):
                detected_prov = prov_name
                break

    if detected_prov:
        if detected_prov == "DKI Jakarta" and not is_regional_office:
            return "DKI Jakarta (Pusat)", "Pusat"
        return detected_prov, "Daerah"

    if is_regional_office:
        return "Daerah (Lainnya)", "Daerah"

    return "DKI Jakarta (Pusat)", "Pusat"


def classify_geo_meta(row_dict):
    wilayah_label, tipe_label = extract_wilayah_penempatan(row_dict.get("lokasi"))
    is_cek_pdf = (tipe_label == "Cek PDF")
    prov_clean = "DKI Jakarta" if wilayah_label == "DKI Jakarta (Pusat)" else wilayah_label
    pulau = PROVINCE_TO_PULAU.get(prov_clean, "Cek PDF" if is_cek_pdf else "Lainnya")
    inst_low = (row_dict.get("instansi") or "").lower()
    lok_low = (row_dict.get("lokasi") or "").lower()
    combined = f"{inst_low} {lok_low}"

    is_pemprov = bool(re.search(r"\b(pemerintah provinsi|pemprov)\b", combined))
    is_kab_kota = bool(
        re.search(r"\b(pemerintah kabupaten|pemerintah kota|pemkab|pemkot|kabupaten|kota|kab\.)\b", combined)
    )
    if not is_kab_kota and not is_cek_pdf and wilayah_label != "DKI Jakarta (Pusat)":
        for city_rx, _ in COMPILED_CITY_RULES:
            if city_rx.search(lok_low):
                is_kab_kota = True
                break

    if is_cek_pdf:
        tingkat = "CEK PDF"
    elif tipe_label == "Pusat" and not is_pemprov and not is_kab_kota:
        tingkat = "PUSAT"
    elif is_pemprov:
        tingkat = "PEMPROV"
    elif is_kab_kota:
        tingkat = "KAB-KOTA"
    else:
        tingkat = "PROVINSI"

    is_madiun_raya = (not is_cek_pdf) and bool(MADIUN_RAYA_RX.search(combined))
    is_jatim = (not is_cek_pdf) and (prov_clean == "Jawa Timur")
    is_pusat_jkt = (wilayah_label == "DKI Jakarta (Pusat)")

    return {
        "wilayah": wilayah_label,
        "tipe": tipe_label,
        "provinsi": prov_clean,
        "pulau": pulau,
        "tingkat": tingkat,
        "is_madiun_raya": is_madiun_raya,
        "is_jatim": is_jatim,
        "is_pusat_jkt": is_pusat_jkt,
        "is_cek_pdf": is_cek_pdf,
    }


def _extract_known_geo_tokens(chunk):
    low = re.sub(r"\s+", " ", chunk.strip().lower())
    if not low:
        return []

    known_phrases = set(PULAU_ALIASES.keys()) | set(PROV_ALIASES.keys()) | set(CITY_TO_PROVINCE.keys())
    for prov_name, _ in COMPILED_PROVINCE_RULES:
        known_phrases.add(prov_name.lower())

    if low in known_phrases:
        return [chunk.strip()]

    found = []
    remaining = low
    for phrase in sorted(known_phrases, key=len, reverse=True):
        pat = re.compile(rf"(?<![a-z0-9]){re.escape(phrase)}(?![a-z0-9])")
        if pat.search(remaining):
            found.append(phrase.title() if len(phrase) > 3 else phrase.upper())
            remaining = pat.sub(" ", remaining)

    leftover = [w for w in remaining.split() if len(w) >= 3 and w not in ("dan", "kota", "kab", "kabupaten", "provinsi", "pulau")]
    if found:
        for w in leftover:
            found.append(w.title())
        return found

    return [chunk.strip()]


def parse_geo_filter(scope_raw, area_raw):
    raw_s = (scope_raw or "").strip()
    scope_norm = raw_s.upper()
    extra_chunks = []

    if scope_norm in ("KABUPATEN", "KOTA", "KAB", "KAB/KOTA", "KABUPATEN/KOTA"):
        scope_norm = "KAB-KOTA"
    elif scope_norm in ("PEMERINTAH PROVINSI",):
        scope_norm = "PEMPROV"
    elif scope_norm and scope_norm not in ("PUSAT", "PEMPROV", "KAB-KOTA", "PROVINSI", "PULAU"):
        extra_chunks = [t.strip() for t in re.split(r"[,;|]+", raw_s) if t.strip()]
        scope_norm = ""

    raw_chunks = extra_chunks + [t.strip() for t in re.split(r"[,;|]+", area_raw or "") if t.strip()]
    tokens = []
    seen = set()
    for ch in raw_chunks:
        for tok in _extract_known_geo_tokens(ch):
            if tok.lower() not in seen:
                seen.add(tok.lower())
                tokens.append(tok)
    return {"scope": scope_norm, "tokens": tokens}

def match_geo_filter(row_dict, geo_filter):
    meta = classify_geo_meta(row_dict)
    scope = geo_filter.get("scope") or ""
    tokens = geo_filter.get("tokens") or []

    # Kode wilayah ambigu (Cek PDF) tetap disertakan kecuali pengguna mengunci khusus Pemprov/Kab-Kota
    if meta["is_cek_pdf"]:
        if scope in ("PEMPROV", "KAB-KOTA"):
            return False
        return True

    if scope:
        if scope == "PUSAT" and meta["tingkat"] != "PUSAT":
            return False
        elif scope == "PEMPROV" and meta["tingkat"] != "PEMPROV":
            return False
        elif scope == "KAB-KOTA" and meta["tingkat"] != "KAB-KOTA":
            return False
        elif scope == "PROVINSI" and meta["tipe"] != "Daerah":
            return False
        elif scope == "PULAU" and meta["pulau"] == "Lainnya" and not tokens:
            return False

    if tokens:
        inst_low = (row_dict.get("instansi") or "").lower()
        lok_low = (row_dict.get("lokasi") or "").lower()
        prov_low = meta["provinsi"].lower()
        pulau_low = meta["pulau"].lower()
        matched_any = False

        for tok in tokens:
            t_low = tok.lower().strip()
            if not t_low:
                continue
            if t_low in PULAU_ALIASES:
                if meta["pulau"] == PULAU_ALIASES[t_low]:
                    matched_any = True
                    break
            if t_low in PROV_ALIASES:
                if meta["provinsi"] == PROV_ALIASES[t_low]:
                    matched_any = True
                    break
            if t_low == pulau_low or t_low in pulau_low:
                matched_any = True
                break
            if t_low == prov_low or t_low in prov_low:
                matched_any = True
                break
            if t_low in lok_low or t_low in inst_low:
                matched_any = True
                break

        if not matched_any:
            return False

    return True



def normalize_edu_text(text):
    s = re.sub(r"\s+", " ", (text or "").strip().lower())
    for pattern, replacement in JENJANG_PREFIX_MAP:
        s = re.sub(pattern, replacement, s)
    return s


def extract_strata(norm_text):
    for strata_code, rx in STRATA_PATTERNS:
        if rx.search(norm_text):
            return strata_code
    return None


def strip_strata_prefix(norm_text):
    for _, rx in STRATA_PATTERNS:
        norm_text = rx.sub("", norm_text).strip(" -/")
    return norm_text


def parse_jenis_formasi_list(raw_input):
    parts = [p.strip() for p in re.split(r"[,|]+", raw_input or "") if p.strip()]
    result = []
    seen = set()
    for part in parts:
        mapped = JENIS_FORMASI_ALIAS.get(part.lower(), part.upper())
        if mapped not in seen:
            seen.add(mapped)
            result.append(mapped)
    return result


def parse_edu_list(raw_input):
    parts = [p.strip() for p in re.split(r"[,|]+", raw_input or "") if p.strip()]
    result = []
    seen = set()
    for part in parts:
        norm = normalize_edu_text(part)
        if norm and norm not in seen:
            seen.add(norm)
            result.append(norm)
    return result


def get_scrape_timestamps(conn, db_file):
    row = conn.execute("SELECT ts FROM runs WHERE ok = 1 ORDER BY id DESC LIMIT 1").fetchone()
    if row and row["ts"]:
        try:
            dt_utc = datetime.strptime(row["ts"], "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=timezone.utc)
            dt_wib = dt_utc.astimezone(WIB)
            return dt_wib.strftime("%d %b %Y %H:%M WIB"), dt_wib.strftime("%Y-%m-%d_%H-%M")
        except ValueError:
            pass

    dt_fallback = datetime.fromtimestamp(db_file.stat().st_mtime, tz=timezone.utc).astimezone(WIB)
    return dt_fallback.strftime("%d %b %Y %H:%M WIB"), dt_fallback.strftime("%Y-%m-%d_%H-%M")


def prompt_optional(label):
    return input(f"{label} (bisa dikosongkan): ").strip()


def prompt_required(label):
    while True:
        val = input(f"{label} (wajib diisi): ").strip()
        if val:
            return val
        print("  [!] Bagian ini wajib diisi, silakan ketik nilai yang dicari.")


def format_rupiah(nominal):
    if nominal is None:
        return None
    return f"Rp {int(nominal):,}".replace(",", ".")


def format_gaji(gaji_min, gaji_max):
    low = format_rupiah(gaji_min)
    high = format_rupiah(gaji_max)
    if low and high:
        if low == high:
            return low
        return f"{low} – {high}"
    return low or high or "-"


def format_usia(usia_min, usia_max):
    if usia_min is not None and usia_max is not None:
        return f"{usia_min} – {usia_max} tahun"
    if usia_min is not None:
        return f"Min. {usia_min} tahun"
    if usia_max is not None:
        return f"Maks. {usia_max} tahun"
    return "-"


def format_persyaratan(syarat_json):
    if not syarat_json:
        return "-"
    try:
        items = json.loads(syarat_json)
    except json.JSONDecodeError:
        return clean_bkn_html(syarat_json)
    if not items:
        return "-"

    blocks = []
    for idx, item in enumerate(items, 1):
        nama = clean_bkn_html(item.get("nama"))
        status = "Wajib" if item.get("mandatory") else "Opsional"
        blocks.append(f"{idx}. [{status}] {nama}")
    return "\n\n".join(blocks)


def classify_syarat_flags(syarat_json, butuh_str=0):
    """Kembalikan tuple boolean (has_toefl, has_cert_or_str, has_akreditasi)."""
    texts = []
    if syarat_json:
        try:
            items = json.loads(syarat_json)
            texts = [clean_bkn_html(x.get("nama")) for x in items if isinstance(x, dict)]
        except json.JSONDecodeError:
            texts = [clean_bkn_html(syarat_json)]

    combined = " \n ".join(texts).lower()
    has_toefl = bool(re.search(r"\b(toefl|ielts|toeic|ept|bahasa inggris)\b", combined))
    has_cert = bool(
        butuh_str
        or re.search(
            r"\b(portofolio|portfolio|hasil karya|sertifikat keahlian|sertifikat kompetensi|sertifikasi|bnsp|\bskk\b|surat tanda registrasi|\bstr\b)\b",
            combined,
        )
    )
    has_akred = bool(re.search(r"\b(akreditasi|ban-pt|pddikti|lam-ptkes|lamemba|laminfokom)\b", combined))
    return has_toefl, has_cert, has_akred


def extract_syarat_keywords(syarat_json, butuh_str=0):
    texts = []
    if syarat_json:
        try:
            items = json.loads(syarat_json)
            texts = [clean_bkn_html(x.get("nama")) for x in items if isinstance(x, dict)]
        except json.JSONDecodeError:
            texts = [clean_bkn_html(syarat_json)]

    combined = " \n ".join(texts).lower()
    if not combined.strip() and not butuh_str:
        return "-"

    tags = []

    if re.search(r"\b(toefl|ielts|toeic|ept|bahasa inggris)\b", combined):
        m_score = re.search(r"(?:toefl|ept)[^0-9]{0,25}\b([456]\d{2})\b", combined)
        m_ielts = re.search(r"ielts[^0-9]{0,20}\b([4-8](?:[.,][05])?)\b", combined)
        if m_score:
            tags.append(f"TOEFL (Min. {m_score.group(1)})")
        elif m_ielts:
            tags.append(f"IELTS (Min. {m_ielts.group(1)})")
        else:
            tags.append("Sertifikat Bahasa Inggris / TOEFL")

    if re.search(r"\b(akreditasi|ban-pt|pddikti|lam-ptkes|lamemba|laminfokom)\b", combined):
        if re.search(r"\bunggul\b", combined):
            tags.append("Akreditasi (Unggul)")
        elif re.search(r"\bbaik sekali\b", combined):
            tags.append("Akreditasi (Baik Sekali)")
        elif re.search(r"\b(terakreditasi\s+a|peringkat\s+a)\b", combined):
            tags.append("Akreditasi (A)")
        else:
            tags.append("Sertifikat Akreditasi")

    if re.search(r"\b(portofolio|portfolio|hasil karya)\b", combined):
        tags.append("Portofolio")

    if re.search(r"\b(sertifikat keahlian|sertifikat kompetensi|sertifikasi|bnsp|\bskk\b)\b", combined):
        tags.append("Sertifikat Keahlian/Kompetensi")

    if not butuh_str and re.search(r"\b(surat tanda registrasi|\bstr\b)\b", combined):
        tags.append("STR")

    if re.search(r"\b(tidak\s+(?:akan\s+)?(?:mengajukan\s+)?pindah|bersedia\s+mengabdi)\b", combined):
        m_yr = re.search(
            r"(?:tidak\s+(?:akan\s+)?(?:mengajukan\s+)?pindah|bersedia\s+mengabdi)[^0-9\n]{0,50}\b(\d{1,2})\s*(?:\([^)]+\))?\s*tahun\b",
            combined,
        )
        if m_yr:
            tags.append(f"Tidak Pindah (Min. {m_yr.group(1)} Thn)")
        else:
            tags.append("Tidak Pindah / Ikatan Dinas")

    if re.search(r"\b(narkoba|napza|psikotropika)\b", combined):
        tags.append("Bebas Narkoba/NAPZA")

    if re.search(r"\bbuta warna\b", combined):
        tags.append("Tidak Buta Warna")
    if re.search(r"\btinggi badan\b", combined):
        tags.append("Syarat Tinggi Badan")
    if re.search(r"\b(sehat jasmani|sehat rohani|surat keterangan sehat)\b", combined):
        tags.append("Ket. Sehat")

    if re.search(r"\b(skck|catatan kepolisian)\b", combined):
        tags.append("SKCK")

    if re.search(r"\b(sim\s*[abc]|surat izin mengemudi)\b", combined):
        tags.append("SIM")

    return ", ".join(tags) if tags else "-"


def safe_sheet_name(raw_name, used_names):
    cleaned = re.sub(r"[\\/*?:\[\]']", " ", raw_name or "Tanpa Instansi")
    cleaned = re.sub(r"\s+", " ", cleaned).strip() or "Tanpa Instansi"
    base = cleaned[:31]
    candidate = base
    counter = 2
    while candidate.lower() in used_names:
        suffix = f" ({counter})"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        counter += 1
    used_names.add(candidate.lower())
    return candidate


def safe_filename_part(text, max_len=45):
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", (text or "").strip().upper()).strip("_")
    return cleaned[:max_len] or "FILTER"


def estimate_row_height(row_values, col_widths):
    max_lines = 1
    for col_idx, val in enumerate(row_values):
        text = str(val or "")
        width = max(col_widths[col_idx] - 3, 10)
        lines = 0
        for para in text.splitlines() or [""]:
            lines += max(1, (len(para) // width) + 1)
        if lines > max_lines:
            max_lines = lines
    return max(28, min(max_lines * 15 + 10, 420))


def add_sheet_nav_bar(ws, total_cols, context_title):
    """Tambahkan bilah navigasi cepat '← Kembali ke Dashboard' di Baris 1 setiap sheet data."""
    ws.row_dimensions[1].height = 26
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
    ws.merge_cells(start_row=1, start_column=3, end_row=1, end_column=total_cols)

    nav_fill = PatternFill(fill_type="solid", fgColor="ECFDF5")
    ctx_fill = PatternFill(fill_type="solid", fgColor="F8FAFC")
    nav_border = Border(
        bottom=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
    )
    ctx_border = Border(bottom=Side(style="thin", color="CBD5E1"))

    back_cell = ws.cell(row=1, column=1, value="← Kembali ke Dashboard")
    back_cell.hyperlink = "#'Dashboard'!A1"
    back_cell.font = Font(name="Calibri", size=10, bold=True, underline="single", color="0F766E")
    back_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ctx_cell = ws.cell(row=1, column=3, value=context_title)
    ctx_cell.font = Font(name="Calibri", size=10, bold=True, color="1B365D")
    ctx_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for c in (1, 2):
        cell = ws.cell(row=1, column=c)
        cell.fill = nav_fill
        cell.border = nav_border
    for c in range(3, total_cols + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = ctx_fill
        cell.border = ctx_border


def get_available_jenis_formasi(conn, pengadaan):
    sql = "SELECT DISTINCT jenis_formasi FROM formasi WHERE active = 1 AND jenis_formasi IS NOT NULL"
    params = []
    if pengadaan:
        sql += " AND UPPER(jenis_pengadaan) = UPPER(?)"
        params.append(pengadaan)
    sql += " ORDER BY jenis_formasi"
    return [r["jenis_formasi"] for r in conn.execute(sql, params).fetchall()]


def get_unique_pendidikan_terms(conn, pengadaan, jenis_list):
    sql = "SELECT DISTINCT nama_pendidikan FROM formasi WHERE active = 1 AND nama_pendidikan IS NOT NULL"
    params = []
    if pengadaan:
        sql += " AND UPPER(jenis_pengadaan) = UPPER(?)"
        params.append(pengadaan)
    if jenis_list:
        j_clauses = []
        for jf in jenis_list:
            j_clauses.append("UPPER(jenis_formasi) LIKE UPPER(?)")
            params.append(f"%{jf}%")
        sql += " AND (" + " OR ".join(j_clauses) + ")"

    terms = set()
    for row in conn.execute(sql, params).fetchall():
        for part in row["nama_pendidikan"].split("|"):
            cleaned = part.strip()
            if cleaned:
                terms.add(cleaned)
    return sorted(terms)


def edu_exact_match(nama_pendidikan, target_term):
    if not nama_pendidikan or not target_term:
        return 0
    target_norm = normalize_edu_text(target_term)
    if not target_norm:
        return 0
    target_has_strata = extract_strata(target_norm) is not None

    for part in str(nama_pendidikan).split("|"):
        part_norm = normalize_edu_text(part)
        if not part_norm:
            continue
        if target_has_strata:
            if part_norm == target_norm:
                return 1
        else:
            if strip_strata_prefix(part_norm) == target_norm:
                return 1
    return 0


def similarity_score(prodi_query, prodi_candidate):
    full_ratio = difflib.SequenceMatcher(None, prodi_query, prodi_candidate).ratio()
    q_words = [w for w in prodi_query.split() if len(w) > 1]
    c_words = [w for w in prodi_candidate.split() if len(w) > 1]
    if not q_words or not c_words:
        return full_ratio

    word_scores = []
    for qw in q_words:
        best_w = max(difflib.SequenceMatcher(None, qw, cw).ratio() for cw in c_words)
        word_scores.append(best_w)
    avg_word_score = sum(word_scores) / len(word_scores)
    return (0.4 * full_ratio) + (0.6 * avg_word_score)


def find_closest_pendidikan_for_term(candidates, norm_query, top_n=5):
    query_strata = extract_strata(norm_query)
    allowed_strata = ALLOWED_STRATA_GROUPS.get(query_strata) if query_strata else None
    prodi_query = strip_strata_prefix(norm_query)

    scored = []
    for cand in candidates:
        norm_cand = normalize_edu_text(cand)
        cand_strata = extract_strata(norm_cand)

        if allowed_strata is not None and cand_strata not in allowed_strata:
            continue

        prodi_cand = strip_strata_prefix(norm_cand)
        score = similarity_score(prodi_query, prodi_cand)
        if query_strata and cand_strata == query_strata:
            score += 0.03
        scored.append((score, cand))

    scored.sort(key=lambda x: (-x[0], x[1]))
    picks = [cand for score, cand in scored if score >= 0.65][:top_n]
    if picks:
        return picks
    return [cand for _, cand in scored[:3]]


def resolve_edu_terms(conn, pengadaan, instansi, jabatan, lokasi, jenis_list, edu_list):
    candidates = get_unique_pendidikan_terms(conn, pengadaan, jenis_list)
    if not candidates:
        candidates = get_unique_pendidikan_terms(conn, pengadaan, [])

    final_terms = []
    seen = set()
    for norm_edu in edu_list:
        direct_rows = fetch_rows(conn, pengadaan, instansi, jabatan, lokasi, jenis_list, [norm_edu])
        if direct_rows:
            print(f"  [OK] Prodi spesifik ditemukan: {norm_edu.upper()}")
            if norm_edu not in seen:
                seen.add(norm_edu)
                final_terms.append(norm_edu)
        else:
            strata_label = extract_strata(norm_edu) or "SEMUA JENJANG"
            print(f"\n[Info] Pendidikan '{norm_edu}' tidak ditemukan persis. Mencari prodi mirip (Strata: {strata_label})...")
            similar = find_closest_pendidikan_for_term(candidates, norm_edu)
            if similar:
                print("  Jurusan mirip yang dipakai:")
                for term in similar:
                    print(f"  - {term}")
                    if term not in seen:
                        seen.add(term)
                        final_terms.append(term)
            else:
                print(f"  [!] Tidak ada jurusan mirip yang cocok pada strata {strata_label}.")
    return final_terms


import hashlib


def make_formasi_key(instansi, nama_jabatan, lokasi, jenis_formasi, nama_pendidikan):
    raw = "|".join(
        re.sub(r"\s+", " ", (val or "").strip().lower())
        for val in (instansi, nama_jabatan, lokasi, jenis_formasi, nama_pendidikan)
    )
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:24]


def ensure_rasio_table(conn):
    try:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS rasio_pelamar (
                formasi_key TEXT PRIMARY KEY,
                formasi_id TEXT,
                instansi TEXT NOT NULL,
                nama_jabatan TEXT NOT NULL,
                lokasi TEXT NOT NULL,
                jenis_formasi TEXT NOT NULL,
                nama_pendidikan TEXT NOT NULL,
                kuota INTEGER NOT NULL DEFAULT 0,
                jumlah_pelamar INTEGER NOT NULL,
                rasio REAL NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.commit()
    except sqlite3.OperationalError:
        pass


def load_rasio_map(conn):
    ensure_rasio_table(conn)
    try:
        cur = conn.execute(
            "SELECT formasi_key, jumlah_pelamar, rasio, updated_at FROM rasio_pelamar"
        )
        return {
            row["formasi_key"]: {
                "jumlah_pelamar": int(row["jumlah_pelamar"]),
                "rasio": float(row["rasio"]),
                "updated_at": row["updated_at"],
            }
            for row in cur.fetchall()
        }
    except sqlite3.OperationalError:
        return {}


def format_rasio_label(rasio_val):
    if rasio_val is None:
        return "-"
    return f"1 : {rasio_val:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")


def get_rasio_font(rasio_val):
    if rasio_val is None:
        return Font(name="Calibri", size=11, bold=False, color="64748B")
    if rasio_val <= 5.0:
        return Font(name="Calibri", size=11, bold=True, color="15803D")
    if rasio_val <= 20.0:
        return Font(name="Calibri", size=11, bold=True, color="1D4ED8")
    return Font(name="Calibri", size=11, bold=True, color="B91C1C")


def fetch_rows(conn, pengadaan, instansi, jabatan, lokasi, jenis_list, edu_terms):
    where = ["f.active = 1"]
    params = []

    if pengadaan:
        where.append("UPPER(f.jenis_pengadaan) = UPPER(?)")
        params.append(pengadaan)

    if instansi:
        where.append("LOWER(COALESCE(f.instansi, '')) LIKE ?")
        params.append(f"%{instansi.lower()}%")

    if jabatan:
        where.append("LOWER(COALESCE(f.nama_jabatan, '')) LIKE ?")
        params.append(f"%{jabatan.lower()}%")

    if lokasi:
        where.append("LOWER(COALESCE(f.lokasi, '')) LIKE ?")
        params.append(f"%{lokasi.lower()}%")

    if jenis_list:
        j_clauses = []
        for jf in jenis_list:
            j_clauses.append("UPPER(COALESCE(f.jenis_formasi, '')) LIKE UPPER(?)")
            params.append(f"%{jf}%")
        where.append("(" + " OR ".join(j_clauses) + ")")

    edu_clauses = []
    for term in edu_terms:
        edu_clauses.append("EDU_EXACT_MATCH(COALESCE(f.nama_pendidikan, ''), ?) = 1")
        params.append(term)
    if edu_clauses:
        where.append("(" + " OR ".join(edu_clauses) + ")")

    sql = f"""
        SELECT
            f.instansi,
            f.nama_jabatan,
            f.jumlah,
            f.usia_min,
            f.usia_max,
            f.jenis_formasi,
            f.gaji_min,
            f.gaji_max,
            f.lokasi,
            f.nama_pendidikan,
            f.butuh_str,
            f.jobdesc,
            s.json AS syarat_json
        FROM formasi f
        LEFT JOIN syarat s ON s.hash = f.syarat_hash
        WHERE {' AND '.join(where)}
        ORDER BY
            f.instansi ASC,
            COALESCE(f.gaji_max, 0) DESC,
            COALESCE(f.gaji_min, 0) DESC,
            COALESCE(f.jumlah, 0) DESC,
            f.nama_jabatan ASC,
            f.lokasi ASC
    """
    rasio_map = load_rasio_map(conn)
    out = []
    for r in conn.execute(sql, params).fetchall():
        d = dict(r)
        fkey = make_formasi_key(
            d.get("instansi"),
            d.get("nama_jabatan"),
            d.get("lokasi"),
            d.get("jenis_formasi"),
            d.get("nama_pendidikan"),
        )
        d["_formasi_key"] = fkey
        rinfo = rasio_map.get(fkey)
        d["jumlah_pelamar"] = rinfo["jumlah_pelamar"] if rinfo else None
        d["rasio"] = rinfo["rasio"] if rinfo else None
        out.append(d)
    return out


def make_label_list(show_val=False, show_percent=False, num_fmt=None):
    lbl = DataLabelList()
    lbl.showVal = show_val
    lbl.showPercent = show_percent
    lbl.showCatName = False
    lbl.showSerName = False
    lbl.showLegendKey = False
    if num_fmt:
        lbl.numFmt = num_fmt
    return lbl


def style_kpi_card(ws, start_col, end_col, top_row, title_text, formula_text, num_format, accent_hex):
    title_font = Font(name="Calibri", size=10, bold=True, color="595959")
    value_font = Font(name="Calibri", size=16, bold=True, color=accent_hex)
    card_fill = PatternFill(fill_type="solid", fgColor="F8FAFC")
    top_border = Side(style="medium", color=accent_hex)
    side_border = Side(style="thin", color="D9E1EC")

    ws.merge_cells(start_row=top_row, start_column=start_col, end_row=top_row, end_column=end_col)
    ws.merge_cells(start_row=top_row + 1, start_column=start_col, end_row=top_row + 1, end_column=end_col)

    t_cell = ws.cell(row=top_row, column=start_col, value=title_text)
    t_cell.font = title_font
    t_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    v_cell = ws.cell(row=top_row + 1, column=start_col, value=formula_text)
    v_cell.font = value_font
    v_cell.number_format = num_format
    v_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for r in (top_row, top_row + 1):
        for c in range(start_col, end_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = card_fill
            cell.border = Border(
                top=top_border if r == top_row else None,
                bottom=side_border if r == top_row + 1 else None,
                left=side_border if c == start_col else None,
                right=side_border if c == end_col else None,
            )


def build_master_sheet(ws, global_ranked_items, scrape_display, banner_title="TAB MASTER: SEMUA FORMASI GABUNGAN LINTAS INSTANSI"):
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = f"C{DATA_START_ROW}"

    add_sheet_nav_bar(
        ws,
        len(MASTER_HEADERS),
        f"{banner_title}  |  Data Scrape BKN: {scrape_display}",
    )

    thin_side = Side(style="thin", color="D9D9D9")
    header_border = Border(bottom=Side(style="medium", color="1B365D"))
    row_border = Border(bottom=thin_side, right=thin_side)

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(fill_type="solid", fgColor="1B365D")
    instansi_font = Font(name="Calibri", size=11, bold=True, color="1B365D")
    jabatan_font = Font(name="Calibri", size=12, bold=True, color="0F172A")
    bold_font = Font(name="Calibri", size=11, bold=True)
    pusat_font = Font(name="Calibri", size=10, bold=True, color="1D4ED8")
    daerah_font = Font(name="Calibri", size=10, bold=True, color="B45309")
    cekpdf_font = Font(name="Calibri", size=10, bold=True, color="92400E")
    str_yes_font = Font(name="Calibri", size=11, bold=True, color="B91C1C")
    keyword_font = Font(name="Calibri", size=10, bold=True, color="0F766E")
    ipk_font = Font(name="Calibri", size=11, bold=True, color="5B21B6")
    link_font = Font(name="Calibri", size=10, bold=True, underline="single", color="1D4ED8")
    regular_font = Font(name="Calibri", size=11, bold=False)

    header_row = DATA_START_ROW - 1
    ws.row_dimensions[header_row].height = 28
    for col_idx, h_text in enumerate(MASTER_HEADERS, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = header_border
        cell.alignment = Alignment(
            horizontal="center" if col_idx in (4, 5, 11, 13, 15) else "left",
            vertical="center",
            wrap_text=True,
        )
        ws.column_dimensions[get_column_letter(col_idx)].width = MASTER_COL_WIDTHS[col_idx - 1]

    for row_idx, item in enumerate(global_ranked_items, start=DATA_START_ROW):
        jumlah_int = int(item["jumlah"] or 0)
        pelamar_val = item.get("jumlah_pelamar")
        rasio_val = item.get("rasio")
        butuh_str_int = int(item.get("butuh_str") or 0)
        str_label = "Ya" if butuh_str_int == 1 else "Tidak"
        keywords_label = extract_syarat_keywords(item.get("syarat_json"), butuh_str_int)
        ipk_label = extract_ipk_minimal(item.get("syarat_json"), item.get("jobdesc"))
        urls = extract_announcement_urls(item.get("syarat_json"), item.get("jobdesc"), item.get("instansi", ""))
        url_display = "\n".join(urls) if urls else "-"
        wilayah_label = item["_wilayah"]
        tipe_label = item["_tipe_penempatan"]

        row_vals = [
            item["instansi"] or "-",
            item["nama_jabatan"] or "-",
            jumlah_int,
            int(pelamar_val) if pelamar_val is not None else "-",
            format_rasio_label(rasio_val),
            format_usia(item["usia_min"], item["usia_max"]),
            item["jenis_formasi"] or "-",
            format_gaji(item["gaji_min"], item["gaji_max"]),
            item["lokasi"] or "-",
            wilayah_label,
            tipe_label,
            item["nama_pendidikan"] or "-",
            str_label,
            keywords_label,
            ipk_label,
            url_display,
            clean_bkn_html(item.get("jobdesc")),
            format_persyaratan(item["syarat_json"]),
        ]
        ws.append(row_vals)
        ws.row_dimensions[row_idx].height = estimate_row_height(row_vals, MASTER_COL_WIDTHS)

        for col_idx in range(1, len(MASTER_HEADERS) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = row_border
            if col_idx == 1:
                cell.font = instansi_font
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif col_idx == 2:
                cell.font = jabatan_font
                if item.get("_sheet_name") and item.get("_sheet_row"):
                    cell.hyperlink = f"#'{item['_sheet_name']}'!A{item['_sheet_row']}"
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif col_idx == 3:
                cell.font = bold_font
                cell.number_format = '#,##0" orang"'
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif col_idx == 4:
                cell.font = bold_font if pelamar_val is not None else Font(name="Calibri", size=11, color="64748B")
                if pelamar_val is not None:
                    cell.number_format = '#,##0" pelamar"'
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif col_idx == 5:
                cell.font = get_rasio_font(rasio_val)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif col_idx in (6, 7, 8, 10):
                cell.font = bold_font
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif col_idx == 11:
                cell.font = pusat_font if tipe_label == "Pusat" else (cekpdf_font if tipe_label == "Cek PDF" else daerah_font)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif col_idx == 13:
                cell.font = str_yes_font if str_label == "Ya" else regular_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif col_idx == 14:
                cell.font = keyword_font if keywords_label != "-" else regular_font
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif col_idx == 15:
                cell.font = ipk_font if ipk_label != "-" else regular_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif col_idx == 16:
                if urls:
                    cell.hyperlink = urls[0]
                    cell.font = link_font
                else:
                    cell.font = regular_font
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                cell.font = regular_font
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            if item.get("_has_custom_geo"):
                if item.get("_is_user_target"):
                    cell.fill = PatternFill(fill_type="solid", fgColor="ECFDF5")
                elif item.get("_is_cek_pdf"):
                    cell.fill = PatternFill(fill_type="solid", fgColor="FEF3C7")
            else:
                if item.get("_has_custom_geo"):
                    if item.get("_is_user_target"):
                        cell.fill = PatternFill(fill_type="solid", fgColor="ECFDF5")
                    elif item.get("_is_cek_pdf"):
                        cell.fill = PatternFill(fill_type="solid", fgColor="FEF3C7")
                else:
                    if item.get("_is_jatim"):
                        cell.fill = PatternFill(fill_type="solid", fgColor="ECFDF5")
                    elif item.get("_is_pusat_jkt"):
                        cell.fill = PatternFill(fill_type="solid", fgColor="EFF6FF")
                    elif item.get("_is_cek_pdf"):
                        cell.fill = PatternFill(fill_type="solid", fgColor="FEF3C7")

    last_master_row = DATA_START_ROW + len(global_ranked_items) - 1
    ws.auto_filter.ref = f"A{header_row}:R{last_master_row}"

def build_dashboard(
    wb,
    dash_ws,
    sheet_infos,
    global_ranked_items,
    wilayah_infos,
    jabatan_infos,
    jabatan_totals,
    filter_summary,
    scrape_display,
    export_display,
):
    dash_ws.views.sheetView[0].showGridLines = False

    dash_col_widths = {
        "A": 2,
        "B": 5,
        "C": 28,
        "D": 13,
        "E": 15,
        "F": 11,
        "G": 16,
        "H": 16,
        "I": 3,
        "J": 14,
        "K": 14,
        "L": 13,
        "M": 13,
        "N": 13,
        "O": 13,
        "P": 13,
    }
    for col_letter, width in dash_col_widths.items():
        dash_ws.column_dimensions[col_letter].width = width

    # --- 1. BANNER HEADER EKSEKUTIF + TANGGAL SCRAPE BKN (B2:P3) ---
    dash_ws.row_dimensions[1].height = 8
    dash_ws.row_dimensions[2].height = 28
    dash_ws.row_dimensions[3].height = 22
    dash_ws.row_dimensions[4].height = 8

    navy_fill = PatternFill(fill_type="solid", fgColor="1B365D")
    sub_navy_fill = PatternFill(fill_type="solid", fgColor="24477A")
    scrape_badge_fill = PatternFill(fill_type="solid", fgColor="0F766E")

    dash_ws.merge_cells("B2:L2")
    dash_ws.merge_cells("M2:P2")
    dash_ws.merge_cells("B3:L3")
    dash_ws.merge_cells("M3:P3")

    title_cell = dash_ws["B2"]
    title_cell.value = "DASHBOARD EKSEKUTIF PEMANTAU FORMASI CPNS"
    title_cell.font = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    scrape_hdr_cell = dash_ws["M2"]
    scrape_hdr_cell.value = f"DATA SCRAPE BKN: {scrape_display}"
    scrape_hdr_cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    scrape_hdr_cell.alignment = Alignment(horizontal="center", vertical="center")

    sub_cell = dash_ws["B3"]
    sub_cell.value = filter_summary
    sub_cell.font = Font(name="Calibri", size=10, italic=True, color="DCE6F2")
    sub_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    export_sub_cell = dash_ws["M3"]
    export_sub_cell.value = f"Diekspor ke Excel: {export_display}"
    export_sub_cell.font = Font(name="Calibri", size=9, italic=True, color="CCFBF1")
    export_sub_cell.alignment = Alignment(horizontal="center", vertical="center")

    for c in range(2, 13):
        dash_ws.cell(row=2, column=c).fill = navy_fill
        dash_ws.cell(row=3, column=c).fill = sub_navy_fill
    for c in range(13, 17):
        dash_ws.cell(row=2, column=c).fill = scrape_badge_fill
        dash_ws.cell(row=3, column=c).fill = scrape_badge_fill

    # Posisi tabel ringkasan per instansi (Baris 39+)
    summary_title_row = 39
    summary_header_row = 40
    summary_start_row = 41
    n_inst = len(sheet_infos)
    summary_end_row = summary_start_row + n_inst - 1
    summary_total_row = summary_end_row + 1

    # --- 2. BARIS 5 KARTU KPI SIMETRIS (B:D, E:G, H:J, K:M, N:P) ---
    dash_ws.row_dimensions[5].height = 19
    dash_ws.row_dimensions[6].height = 28
    dash_ws.row_dimensions[7].height = 10

    style_kpi_card(
        dash_ws, 2, 4, 5,
        "TOTAL INSTANSI",
        f"=COUNTA(C{summary_start_row}:C{summary_end_row})",
        '#,##0" Instansi"',
        "1B365D",
    )
    style_kpi_card(
        dash_ws, 5, 7, 5,
        "TOTAL PAKET FORMASI",
        f"=SUM(D{summary_start_row}:D{summary_end_row})",
        '#,##0" Formasi"',
        "2E75B6",
    )
    style_kpi_card(
        dash_ws, 8, 10, 5,
        "TOTAL KUOTA KEBUTUHAN",
        f"=SUM(E{summary_start_row}:E{summary_end_row})",
        '#,##0" Orang"',
        "0F766E",
    )
    style_kpi_card(
        dash_ws, 11, 13, 5,
        "GAJI TERTINGGI (MAKSIMAL)",
        f"=MAX(G{summary_start_row}:G{summary_end_row})",
        '"Rp "#,##0',
        "B45309",
    )
    style_kpi_card(
        dash_ws, 14, 16, 5,
        "RATA-RATA GAJI TOP FORMASI",
        f'=AVERAGEIF(G{summary_start_row}:G{summary_end_row},">0")',
        '"Rp "#,##0',
        "6D28D9",
    )

    # --- 3. AREA VISUALISASI 4 DIAGRAM GRAFIK LEGA (Kiri: B..H, Gutter: I, Kanan: J..P) ---
    for r in range(8, 39):
        dash_ws.row_dimensions[r].height = 18

    chart_cat_end = min(summary_end_row, summary_start_row + 9)

    # Helper non-hidden (kolom R:S, baris 40+ teks putih) agar Excel selalu merender Doughnut Chart
    ghost_font = Font(name="Calibri", size=8, color="FFFFFF")
    dash_ws.column_dimensions["R"].width = 3
    dash_ws.column_dimensions["S"].width = 3
    h_r = dash_ws.cell(row=summary_header_row, column=18, value="Instansi")
    h_s = dash_ws.cell(row=summary_header_row, column=19, value="Total Kuota")
    h_r.font = ghost_font
    h_s.font = ghost_font
    top_n_chart = min(n_inst, 10)
    for idx_h in range(top_n_chart):
        src_r = summary_start_row + idx_h
        dst_r = summary_start_row + idx_h
        c_r = dash_ws.cell(row=dst_r, column=18, value=f"=C{src_r}")
        c_s = dash_ws.cell(row=dst_r, column=19, value=f"=E{src_r}")
        c_r.font = ghost_font
        c_s.font = ghost_font
    doughnut_end_row = summary_start_row + top_n_chart - 1
    if n_inst > 10:
        lainnya_r = summary_start_row + 10
        c_r = dash_ws.cell(row=lainnya_r, column=18, value=f"Instansi Lainnya ({n_inst - 10})")
        c_s = dash_ws.cell(row=lainnya_r, column=19, value=f"=SUM(E{summary_start_row + 10}:E{summary_end_row})")
        c_r.font = ghost_font
        c_s.font = ghost_font
        doughnut_end_row = lainnya_r

    # Helper Top 10 Gaji Tertinggi Aktual (kolom T:U, teks putih agar selalu dirender Excel)
    dash_ws.column_dimensions["T"].width = 3
    dash_ws.column_dimensions["U"].width = 3
    h_t = dash_ws.cell(row=summary_header_row, column=20, value="Instansi Top Gaji")
    h_u = dash_ws.cell(row=summary_header_row, column=21, value="Gaji Tertinggi")
    h_t.font = ghost_font
    h_u.font = ghost_font
    top_salary_infos = sorted(
        [x for x in sheet_infos if x.get("max_gaji", 0) > 0],
        key=lambda x: (-x["max_gaji"], x["instansi"]),
    )[:10]
    top_salary_asc = list(reversed(top_salary_infos))
    for idx_s, s_info in enumerate(top_salary_asc):
        dst_r = summary_start_row + idx_s
        c_t = dash_ws.cell(row=dst_r, column=20, value=s_info["instansi"])
        c_u = dash_ws.cell(row=dst_r, column=21, value=int(s_info["max_gaji"]))
        c_t.font = ghost_font
        c_u.font = ghost_font
        c_u.number_format = '"Rp "#,##0'
    salary_chart_end = summary_start_row + max(len(top_salary_asc), 1) - 1

    # Chart 1 (Kiri Atas: B8): Kuota Kebutuhan per Instansi (Top 10)
    c1 = BarChart()
    c1.type = "bar"
    c1.style = 10
    c1.grouping = "clustered"
    c1.title = "Kuota Kebutuhan per Instansi - Top 10 (Orang)"
    c1.title.overlay = False
    c1.x_axis.title = None
    c1.y_axis.title = None
    c1.x_axis.delete = False
    c1.y_axis.delete = False
    c1.y_axis.number_format = "#,##0"
    c1.y_axis.sourceLinked = False
    c1.legend = None
    c1.width = 18.5
    c1.height = 8.6
    data1 = Reference(dash_ws, min_col=5, min_row=summary_header_row, max_row=chart_cat_end)
    cats1 = Reference(dash_ws, min_col=3, min_row=summary_start_row, max_row=chart_cat_end)
    c1.add_data(data1, titles_from_data=True)
    c1.set_categories(cats1)
    c1.dataLabels = make_label_list(show_val=True, num_fmt="#,##0")
    if c1.series:
        c1.series[0].graphicalProperties.solidFill = "1B365D"
    dash_ws.add_chart(c1, "B8")

    # Chart 2 (Kanan Atas: J8): Estimasi Gaji Tertinggi per Instansi (Top 10)
    c2 = BarChart()
    c2.type = "bar"
    c2.style = 10
    c2.grouping = "clustered"
    c2.title = "Estimasi Gaji Tertinggi per Instansi - Top 10 (Rp)"
    c2.title.overlay = False
    c2.x_axis.title = None
    c2.y_axis.title = None
    c2.x_axis.delete = False
    c2.y_axis.delete = False
    c2.y_axis.number_format = "#,##0"
    c2.y_axis.sourceLinked = False
    c2.legend = None
    c2.width = 17.4
    c2.height = 8.6
    data2 = Reference(dash_ws, min_col=21, min_row=summary_header_row, max_row=salary_chart_end)
    cats2 = Reference(dash_ws, min_col=20, min_row=summary_start_row, max_row=salary_chart_end)
    c2.add_data(data2, titles_from_data=True)
    c2.set_categories(cats2)
    c2.dataLabels = make_label_list(show_val=True, num_fmt='"Rp "#,##0')
    if c2.series:
        c2.series[0].graphicalProperties.solidFill = "0F766E"
    dash_ws.add_chart(c2, "J8")

    # Chart 3 (Kiri Bawah: B23): Proporsi Distribusi Kuota (Top 10 + Lainnya)
    c3 = DoughnutChart()
    c3.style = 10
    c3.holeSize = 55
    c3.title = "Proporsi Distribusi Kuota - Top 10 Instansi (%)"
    c3.title.overlay = False
    c3.legend.position = "r"
    c3.legend.overlay = False
    c3.width = 18.5
    c3.height = 8.8
    data3 = Reference(dash_ws, min_col=19, min_row=summary_header_row, max_row=doughnut_end_row)
    cats3 = Reference(dash_ws, min_col=18, min_row=summary_start_row, max_row=doughnut_end_row)
    c3.add_data(data3, titles_from_data=True)
    c3.set_categories(cats3)
    c3.dataLabels = make_label_list(show_percent=True)
    if hasattr(c3, "plot_visible_only"):
        c3.plot_visible_only = False
    dash_ws.add_chart(c3, "B23")

    # Chart 4 (Kanan Bawah: J23): Paket Formasi vs Total Kuota (Top 10)
    c4 = BarChart()
    c4.type = "col"
    c4.style = 10
    c4.grouping = "clustered"
    c4.gapWidth = 95
    c4.overlap = -20
    c4.title = "Paket Formasi vs Total Kuota - Top 10 Instansi"
    c4.title.overlay = False
    c4.x_axis.title = None
    c4.y_axis.title = None
    c4.x_axis.delete = False
    c4.y_axis.delete = False
    c4.y_axis.number_format = "#,##0"
    c4.y_axis.sourceLinked = False
    c4.legend.position = "b"
    c4.legend.overlay = False
    c4.width = 17.4
    c4.height = 8.8
    data4 = Reference(dash_ws, min_col=4, max_col=5, min_row=summary_header_row, max_row=chart_cat_end)
    cats4 = Reference(dash_ws, min_col=3, min_row=summary_start_row, max_row=chart_cat_end)
    c4.add_data(data4, titles_from_data=True)
    c4.set_categories(cats4)
    if len(c4.series) >= 2:
        c4.series[0].graphicalProperties.solidFill = "2E75B6"
        c4.series[1].graphicalProperties.solidFill = "D97706"
    dash_ws.add_chart(c4, "J23")

    # --- 4. TABEL 1: RINGKASAN DINAMIS PER INSTANSI + TAUTAN TAB MASTER (B39:P...) ---
    sec1_font = Font(name="Calibri", size=11, bold=True, color="1B365D")
    tbl_hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    tbl_hdr_fill = PatternFill(fill_type="solid", fgColor="1B365D")
    zebra_fill = PatternFill(fill_type="solid", fgColor="F8FAFC")
    white_fill = PatternFill(fill_type="solid", fgColor="FFFFFF")
    total_fill = PatternFill(fill_type="solid", fgColor="E2E8F0")

    thin_border = Border(
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
    )
    total_border = Border(
        top=Side(style="medium", color="1B365D"),
        bottom=Side(style="double", color="1B365D"),
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
    )

    dash_ws.row_dimensions[summary_title_row].height = 24
    s1_cell = dash_ws.cell(
        row=summary_title_row,
        column=2,
        value=f"1. RINGKASAN EKSEKUTIF PER INSTANSI (DATA SCRAPE: {scrape_display})",
    )
    s1_cell.font = sec1_font

    dash_ws.merge_cells(start_row=summary_title_row, start_column=12, end_row=summary_title_row, end_column=16)
    master_link_cell = dash_ws.cell(
        row=summary_title_row,
        column=12,
        value="BUKA TAB MASTER: SEMUA FORMASI (FILTER WILAYAH & INSTANSI) →",
    )
    master_link_cell.hyperlink = "#'Semua Formasi'!A1"
    master_link_cell.font = Font(name="Calibri", size=10, bold=True, underline="single", color="0F766E")
    master_link_cell.alignment = Alignment(horizontal="right", vertical="center")

    sim_link_row = summary_title_row - 1
    dash_ws.merge_cells(start_row=sim_link_row, start_column=12, end_row=sim_link_row, end_column=16)
    sim_link_cell = dash_ws.cell(
        row=sim_link_row,
        column=12,
        value="BUKA SIMULASI 5 PILIHAN & KALKULATOR SKD/SKB (40:60) →",
    )
    sim_link_cell.hyperlink = "#'Simulasi Pilihan'!A1"
    sim_link_cell.font = Font(name="Calibri", size=10, bold=True, underline="single", color="6D28D9")
    sim_link_cell.alignment = Alignment(horizontal="right", vertical="center")

    dash_ws.row_dimensions[summary_header_row].height = 28
    dash_ws.merge_cells(start_row=summary_header_row, start_column=9, end_row=summary_header_row, end_column=12)
    dash_ws.merge_cells(start_row=summary_header_row, start_column=14, end_row=summary_header_row, end_column=16)

    t1_headers = [
        (2, "No."),
        (3, "Nama Instansi"),
        (4, "Paket Formasi"),
        (5, "Kuota Kebutuhan"),
        (6, "Porsi Kuota"),
        (7, "Gaji Tertinggi"),
        (8, "Gaji Terendah (#1)"),
        (9, "Jabatan Gaji Tertinggi (#1)"),
        (13, "Kuota #1"),
        (14, "Lokasi Penempatan Jabatan #1"),
    ]
    for col_i, h_text in t1_headers:
        cell = dash_ws.cell(row=summary_header_row, column=col_i, value=h_text)
        cell.font = tbl_hdr_font
        cell.alignment = Alignment(
            horizontal="center" if col_i in (2, 4, 5, 6, 13) else "left",
            vertical="center",
            wrap_text=True,
        )
    for col_i in range(2, 17):
        c = dash_ws.cell(row=summary_header_row, column=col_i)
        c.fill = tbl_hdr_fill
        c.border = thin_border

    for idx, info in enumerate(sheet_infos, start=1):
        r = summary_start_row + idx - 1
        sname = info["sheet_name"]
        last_r = DATA_START_ROW + info["row_count"] - 1
        row_fill = zebra_fill if idx % 2 == 0 else white_fill
        dash_ws.row_dimensions[r].height = 24
        dash_ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=12)
        dash_ws.merge_cells(start_row=r, start_column=14, end_row=r, end_column=16)

        c_no = dash_ws.cell(row=r, column=2, value=idx)
        c_inst = dash_ws.cell(row=r, column=3, value=info["instansi"])
        c_inst.hyperlink = f"#'{sname}'!A1"

        c_paket = dash_ws.cell(row=r, column=4, value=f"=COUNTA('{sname}'!A{DATA_START_ROW}:A{last_r})")
        c_kuota = dash_ws.cell(row=r, column=5, value=f"=SUM('{sname}'!B{DATA_START_ROW}:B{last_r})")
        c_porsi = dash_ws.cell(
            row=r,
            column=6,
            value=f"=IF($E${summary_total_row}=0,0,E{r}/$E${summary_total_row})",
        )
        c_gmax = dash_ws.cell(
            row=r,
            column=7,
            value=(
                f'=IFERROR(VALUE(TRIM(SUBSTITUTE(SUBSTITUTE('
                f"""RIGHT(SUBSTITUTE('{sname}'!G{DATA_START_ROW},"–",REPT(" ",100)),100),"Rp",""),".",""))),0)"""
            ),
        )
        c_gmin = dash_ws.cell(
            row=r,
            column=8,
            value=(
                f'=IFERROR(VALUE(TRIM(SUBSTITUTE(SUBSTITUTE('
                f"""LEFT(SUBSTITUTE('{sname}'!G{DATA_START_ROW},"–",REPT(" ",100)),100),"Rp",""),".",""))),0)"""
            ),
        )
        c_jab1 = dash_ws.cell(row=r, column=9, value=f"='{sname}'!A{DATA_START_ROW}")
        c_kuota1 = dash_ws.cell(row=r, column=13, value=f"='{sname}'!B{DATA_START_ROW}")
        c_lok1 = dash_ws.cell(row=r, column=14, value=f"='{sname}'!H{DATA_START_ROW}")

        c_no.number_format = "#,##0"
        c_paket.number_format = "#,##0"
        c_kuota.number_format = '#,##0" orang"'
        c_porsi.number_format = "0.0%"
        c_gmax.number_format = '"Rp "#,##0'
        c_gmin.number_format = '"Rp "#,##0'
        c_kuota1.number_format = '#,##0" orang"'

        for col_i in range(2, 17):
            cell = dash_ws.cell(row=r, column=col_i)
            cell.fill = row_fill
            cell.border = thin_border
            if col_i == 3:
                cell.font = Font(name="Calibri", size=10, bold=True, underline="single", color="1D4ED8")
            elif col_i in (5, 7):
                cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            else:
                cell.font = Font(name="Calibri", size=10, color="1E293B")

            if col_i in (2, 4, 6, 13):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_i in (5, 7, 8):
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    dash_ws.row_dimensions[summary_total_row].height = 26
    dash_ws.merge_cells(start_row=summary_total_row, start_column=9, end_row=summary_total_row, end_column=12)
    dash_ws.merge_cells(start_row=summary_total_row, start_column=14, end_row=summary_total_row, end_column=16)

    dash_ws.cell(row=summary_total_row, column=2, value="-")
    dash_ws.cell(row=summary_total_row, column=3, value="TOTAL / RINGKASAN KESELURUHAN")
    dash_ws.cell(row=summary_total_row, column=4, value=f"=SUM(D{summary_start_row}:D{summary_end_row})")
    dash_ws.cell(row=summary_total_row, column=5, value=f"=SUM(E{summary_start_row}:E{summary_end_row})")
    dash_ws.cell(row=summary_total_row, column=6, value=f"=SUM(F{summary_start_row}:F{summary_end_row})")
    dash_ws.cell(row=summary_total_row, column=7, value=f"=MAX(G{summary_start_row}:G{summary_end_row})")
    dash_ws.cell(
        row=summary_total_row,
        column=8,
        value=f'=AVERAGEIF(H{summary_start_row}:H{summary_end_row},">0")',
    )
    dash_ws.cell(row=summary_total_row, column=9, value="Gaji Tertinggi & Rata-Rata Gaji Dasar")
    dash_ws.cell(row=summary_total_row, column=13, value=f"=SUM(M{summary_start_row}:M{summary_end_row})")
    dash_ws.cell(row=summary_total_row, column=14, value="-")

    dash_ws.cell(row=summary_total_row, column=4).number_format = "#,##0"
    dash_ws.cell(row=summary_total_row, column=5).number_format = '#,##0" orang"'
    dash_ws.cell(row=summary_total_row, column=6).number_format = "0.0%"
    dash_ws.cell(row=summary_total_row, column=7).number_format = '"Rp "#,##0'
    dash_ws.cell(row=summary_total_row, column=8).number_format = '"Rp "#,##0'
    dash_ws.cell(row=summary_total_row, column=13).number_format = '#,##0" orang"'

    for col_i in range(2, 17):
        cell = dash_ws.cell(row=summary_total_row, column=col_i)
        cell.fill = total_fill
        cell.border = total_border
        cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
        if col_i in (2, 4, 6, 13):
            cell.alignment = Alignment(horizontal="center", vertical="center")
        elif col_i in (5, 7, 8):
            cell.alignment = Alignment(horizontal="right", vertical="center")
        else:
            cell.alignment = Alignment(horizontal="left", vertical="center")

    # --- 5. TABEL 2: TOP 15 FORMASI GAJI TERTINGGI & KUOTA TERBESAR (B..P) ---
    top_title_row = summary_total_row + 2
    top_header_row = top_title_row + 1
    top_start_row = top_header_row + 1
    top_items = global_ranked_items[:15]
    top_end_row = top_start_row + len(top_items) - 1

    dash_ws.row_dimensions[top_title_row].height = 22
    t2_cell = dash_ws.cell(
        row=top_title_row,
        column=2,
        value="2. TOP 15 FORMASI DENGAN GAJI TERTINGGI & KUOTA TERBESAR (LINTAS SEMUA INSTANSI)",
    )
    t2_cell.font = sec1_font

    dash_ws.row_dimensions[top_header_row].height = 28
    for c1_m, c2_m in ((6, 7), (8, 9), (10, 12), (13, 14), (15, 16)):
        dash_ws.merge_cells(start_row=top_header_row, start_column=c1_m, end_row=top_header_row, end_column=c2_m)

    top_headers = [
        (2, "Rank"),
        (3, "Instansi"),
        (4, "Kebutuhan"),
        (5, "Jenis Formasi"),
        (6, "Estimasi Gaji"),
        (8, "Rentang Usia"),
        (10, "Jabatan"),
        (13, "Wilayah / Provinsi"),
        (15, "Lokasi Penempatan"),
    ]
    for col_i, h_text in top_headers:
        cell = dash_ws.cell(row=top_header_row, column=col_i, value=h_text)
        cell.font = tbl_hdr_font
        cell.alignment = Alignment(
            horizontal="center" if col_i in (2, 4, 5, 8) else "left",
            vertical="center",
            wrap_text=True,
        )
    for col_i in range(2, 17):
        c = dash_ws.cell(row=top_header_row, column=col_i)
        c.fill = PatternFill(fill_type="solid", fgColor="0F766E")
        c.border = thin_border

    for rank_idx, item in enumerate(top_items, start=1):
        r = top_start_row + rank_idx - 1
        sname = item["_sheet_name"]
        srow = item["_sheet_row"]
        row_fill = zebra_fill if rank_idx % 2 == 0 else white_fill
        dash_ws.row_dimensions[r].height = 28
        for c1_m, c2_m in ((6, 7), (8, 9), (10, 12), (13, 14), (15, 16)):
            dash_ws.merge_cells(start_row=r, start_column=c1_m, end_row=r, end_column=c2_m)

        c_rank = dash_ws.cell(row=r, column=2, value=rank_idx)
        c_inst = dash_ws.cell(row=r, column=3, value=item["instansi"])
        c_inst.hyperlink = f"#'{sname}'!A{srow}"
        c_kuota = dash_ws.cell(row=r, column=4, value=f"='{sname}'!B{srow}")
        c_jenis = dash_ws.cell(row=r, column=5, value=f"='{sname}'!F{srow}")
        c_gaji = dash_ws.cell(row=r, column=6, value=f"='{sname}'!G{srow}")
        c_usia = dash_ws.cell(row=r, column=8, value=f"='{sname}'!E{srow}")
        c_jab = dash_ws.cell(row=r, column=10, value=f"='{sname}'!A{srow}")
        c_wil = dash_ws.cell(row=r, column=13, value=f"='{sname}'!J{srow}")
        c_lok = dash_ws.cell(row=r, column=15, value=f"='{sname}'!H{srow}")

        c_rank.number_format = "#,##0"
        c_kuota.number_format = '#,##0" orang"'

        for col_i in range(2, 17):
            cell = dash_ws.cell(row=r, column=col_i)
            cell.fill = row_fill
            cell.border = thin_border
            if col_i == 3:
                cell.font = Font(name="Calibri", size=10, bold=True, underline="single", color="0F766E")
            elif col_i in (4, 6, 10, 13):
                cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            else:
                cell.font = Font(name="Calibri", size=10, color="1E293B")

            if col_i in (2, 4, 5, 8):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # --- 6. TABEL 3 & GRAFIK WILAYAH: SEBARAN PROVINSI & PENEMPATAN PUSAT VS DAERAH ---
    wil_title_row = top_end_row + 2
    wil_header_row = wil_title_row + 1
    wil_start_row = wil_header_row + 1
    n_wil = len(wilayah_infos)
    wil_end_row = wil_start_row + n_wil - 1
    wil_total_row = wil_end_row + 1
    master_last_row = DATA_START_ROW + len(global_ranked_items) - 1

    dash_ws.row_dimensions[wil_title_row].height = 24
    t3_cell = dash_ws.cell(
        row=wil_title_row,
        column=2,
        value="3. SEBARAN WILAYAH / PROVINSI & PENEMPATAN (PUSAT VS DAERAH)",
    )
    t3_cell.font = sec1_font

    dash_ws.row_dimensions[wil_header_row].height = 28
    dash_ws.merge_cells(start_row=wil_header_row, start_column=7, end_row=wil_header_row, end_column=8)

    w_headers = [
        (2, "No."),
        (3, "Wilayah / Provinsi"),
        (4, "Penempatan"),
        (5, "Paket Formasi"),
        (6, "Porsi Kuota"),
        (7, "Kuota Kebutuhan"),
    ]
    for col_i, h_text in w_headers:
        cell = dash_ws.cell(row=wil_header_row, column=col_i, value=h_text)
        cell.font = tbl_hdr_font
        cell.alignment = Alignment(
            horizontal="center" if col_i in (2, 4, 5, 6) else "left",
            vertical="center",
            wrap_text=True,
        )
    for col_i in range(2, 9):
        c = dash_ws.cell(row=wil_header_row, column=col_i)
        c.fill = PatternFill(fill_type="solid", fgColor="1E3A8A")
        c.border = thin_border

    for idx, winfo in enumerate(wilayah_infos, start=1):
        r = wil_start_row + idx - 1
        row_fill = zebra_fill if idx % 2 == 0 else white_fill
        dash_ws.row_dimensions[r].height = 23
        dash_ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)

        c_no = dash_ws.cell(row=r, column=2, value=idx)
        c_wil = dash_ws.cell(row=r, column=3, value=winfo["wilayah"])
        c_tipe = dash_ws.cell(row=r, column=4, value=winfo["tipe"])
        c_paket = dash_ws.cell(
            row=r,
            column=5,
            value=f"=COUNTIF('Semua Formasi'!$J${DATA_START_ROW}:$J${master_last_row},C{r})",
        )
        c_porsi = dash_ws.cell(
            row=r,
            column=6,
            value=f"=IF($G${wil_total_row}=0,0,G{r}/$G${wil_total_row})",
        )
        c_kuota = dash_ws.cell(
            row=r,
            column=7,
            value=(
                f"=SUMIF('Semua Formasi'!$J${DATA_START_ROW}:$J${master_last_row},"
                f"C{r},'Semua Formasi'!$C${DATA_START_ROW}:$C${master_last_row})"
            ),
        )

        c_no.number_format = "#,##0"
        c_paket.number_format = "#,##0"
        c_porsi.number_format = "0.0%"
        c_kuota.number_format = '#,##0" orang"'

        for col_i in range(2, 9):
            cell = dash_ws.cell(row=r, column=col_i)
            cell.fill = row_fill
            cell.border = thin_border
            if col_i == 3:
                cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            elif col_i == 4:
                is_pusat = winfo["tipe"] == "Pusat"
                cell.font = Font(
                    name="Calibri",
                    size=10,
                    bold=True,
                    color="1D4ED8" if is_pusat else "B45309",
                )
            elif col_i == 7:
                cell.font = Font(name="Calibri", size=10, bold=True, color="0F766E")
            else:
                cell.font = Font(name="Calibri", size=10, color="1E293B")

            if col_i in (2, 4, 5, 6):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_i == 7:
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    dash_ws.row_dimensions[wil_total_row].height = 26
    dash_ws.merge_cells(start_row=wil_total_row, start_column=7, end_row=wil_total_row, end_column=8)
    dash_ws.cell(row=wil_total_row, column=2, value="-")
    dash_ws.cell(row=wil_total_row, column=3, value="TOTAL SEMUA WILAYAH")
    dash_ws.cell(row=wil_total_row, column=4, value=f"{n_wil} Wilayah")
    dash_ws.cell(row=wil_total_row, column=5, value=f"=SUM(E{wil_start_row}:E{wil_end_row})")
    dash_ws.cell(row=wil_total_row, column=6, value=f"=SUM(F{wil_start_row}:F{wil_end_row})")
    dash_ws.cell(row=wil_total_row, column=7, value=f"=SUM(G{wil_start_row}:G{wil_end_row})")

    dash_ws.cell(row=wil_total_row, column=5).number_format = "#,##0"
    dash_ws.cell(row=wil_total_row, column=6).number_format = "0.0%"
    dash_ws.cell(row=wil_total_row, column=7).number_format = '#,##0" orang"'

    for col_i in range(2, 9):
        cell = dash_ws.cell(row=wil_total_row, column=col_i)
        cell.fill = total_fill
        cell.border = total_border
        cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
        if col_i in (2, 4, 5, 6):
            cell.alignment = Alignment(horizontal="center", vertical="center")
        elif col_i == 7:
            cell.alignment = Alignment(horizontal="right", vertical="center")
        else:
            cell.alignment = Alignment(horizontal="left", vertical="center")

    wil_chart_end = min(wil_end_row, wil_start_row + 14)
    c5_height = max(8.8, min(n_wil, 15) * 0.62 + 2.6)
    c5 = BarChart()
    c5.type = "bar"
    c5.style = 10
    c5.grouping = "clustered"
    c5.title = "Sebaran Kuota per Wilayah / Provinsi (Top 15)"
    c5.title.overlay = False
    c5.x_axis.title = None
    c5.y_axis.title = None
    c5.x_axis.delete = False
    c5.y_axis.delete = False
    c5.y_axis.number_format = "#,##0"
    c5.y_axis.sourceLinked = False
    c5.legend = None
    c5.width = 17.4
    c5.height = c5_height
    data5 = Reference(dash_ws, min_col=7, min_row=wil_header_row, max_row=wil_chart_end)
    cats5 = Reference(dash_ws, min_col=3, min_row=wil_start_row, max_row=wil_chart_end)
    c5.add_data(data5, titles_from_data=True)
    c5.set_categories(cats5)
    c5.dataLabels = make_label_list(show_val=True, num_fmt="#,##0")
    if c5.series:
        c5.series[0].graphicalProperties.solidFill = "1E3A8A"
    dash_ws.add_chart(c5, f"J{wil_header_row}")

    wil_chart_bottom_row = wil_header_row + int(c5_height * 28.35 / 23) + 2
    wil_section_bottom = max(wil_total_row, wil_chart_bottom_row)

    # --- 7. TABEL 4 & GRAFIK: REKAP KOMPOSISI PER NAMA JABATAN (LINTAS INSTANSI) ---
    jab_title_row = wil_section_bottom + 2
    jab_header_row = jab_title_row + 1
    jab_start_row = jab_header_row + 1
    n_jab = len(jabatan_infos)
    jab_end_row = jab_start_row + n_jab - 1
    jab_total_row = jab_end_row + 1

    dash_ws.row_dimensions[jab_title_row].height = 24
    t4_cell = dash_ws.cell(
        row=jab_title_row,
        column=2,
        value="4. REKAP KOMPOSISI PER NAMA JABATAN (KUOTA, RENTANG GAJI LINTAS INSTANSI & PERSENTASE SYARAT)",
    )
    t4_cell.font = sec1_font

    dash_ws.row_dimensions[jab_header_row].height = 30
    for c1_m, c2_m in ((3, 5), (8, 9), (11, 12)):
        dash_ws.merge_cells(start_row=jab_header_row, start_column=c1_m, end_row=jab_header_row, end_column=c2_m)

    j_headers = [
        (2, "No."),
        (3, "Nama Jabatan"),
        (6, "Jml Instansi"),
        (7, "Paket Formasi"),
        (8, "Kuota Kebutuhan"),
        (10, "Porsi Kuota"),
        (11, "Rentang Gaji Lintas Instansi"),
        (13, "Gaji Maks."),
        (14, "% Syarat TOEFL"),
        (15, "% Sertifikat/Porto"),
        (16, "% Akreditasi"),
    ]
    for col_i, h_text in j_headers:
        cell = dash_ws.cell(row=jab_header_row, column=col_i, value=h_text)
        cell.font = tbl_hdr_font
        cell.alignment = Alignment(
            horizontal="center" if col_i in (2, 6, 7, 10, 14, 15, 16) else "left",
            vertical="center",
            wrap_text=True,
        )
    for col_i in range(2, 17):
        c = dash_ws.cell(row=jab_header_row, column=col_i)
        c.fill = PatternFill(fill_type="solid", fgColor="5B21B6")
        c.border = thin_border

    for idx, jinfo in enumerate(jabatan_infos, start=1):
        r = jab_start_row + idx - 1
        row_fill = zebra_fill if idx % 2 == 0 else white_fill
        dash_ws.row_dimensions[r].height = 26
        for c1_m, c2_m in ((3, 5), (8, 9), (11, 12)):
            dash_ws.merge_cells(start_row=r, start_column=c1_m, end_row=r, end_column=c2_m)

        c_no = dash_ws.cell(row=r, column=2, value=idx)
        c_jab = dash_ws.cell(row=r, column=3, value=jinfo["jabatan"])
        c_inst_cnt = dash_ws.cell(row=r, column=6, value=jinfo["instansi_count"])
        c_paket = dash_ws.cell(
            row=r,
            column=7,
            value=f"=COUNTIF('Semua Formasi'!$B${DATA_START_ROW}:$B${master_last_row},C{r})",
        )
        c_kuota = dash_ws.cell(
            row=r,
            column=8,
            value=(
                f"=SUMIF('Semua Formasi'!$B${DATA_START_ROW}:$B${master_last_row},"
                f"C{r},'Semua Formasi'!$C${DATA_START_ROW}:$C${master_last_row})"
            ),
        )
        c_porsi = dash_ws.cell(
            row=r,
            column=10,
            value=f"=IF($H${jab_total_row}=0,0,H{r}/$H${jab_total_row})",
        )
        c_grange = dash_ws.cell(row=r, column=11, value=jinfo["gaji_range"])
        c_gmax = dash_ws.cell(row=r, column=13, value=jinfo["gaji_max"])
        c_toefl = dash_ws.cell(row=r, column=14, value=jinfo["pct_toefl"])
        c_cert = dash_ws.cell(row=r, column=15, value=jinfo["pct_cert"])
        c_akred = dash_ws.cell(row=r, column=16, value=jinfo["pct_akred"])

        c_no.number_format = "#,##0"
        c_inst_cnt.number_format = '#,##0" Inst."'
        c_paket.number_format = "#,##0"
        c_kuota.number_format = '#,##0" orang"'
        c_porsi.number_format = "0.0%"
        c_gmax.number_format = '"Rp "#,##0'
        c_toefl.number_format = "0.0%"
        c_cert.number_format = "0.0%"
        c_akred.number_format = "0.0%"

        for col_i in range(2, 17):
            cell = dash_ws.cell(row=r, column=col_i)
            cell.fill = row_fill
            cell.border = thin_border
            if col_i == 3:
                cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            elif col_i in (8, 13):
                cell.font = Font(name="Calibri", size=10, bold=True, color="5B21B6" if col_i == 8 else "0F766E")
            elif col_i in (14, 15, 16):
                val = cell.value or 0
                cell.font = Font(
                    name="Calibri",
                    size=10,
                    bold=val > 0,
                    color="B45309" if val > 0 else "64748B",
                )
            else:
                cell.font = Font(name="Calibri", size=10, color="1E293B")

            if col_i in (2, 6, 7, 10, 14, 15, 16):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_i in (8, 13):
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # Baris Total Rekap Jabatan
    dash_ws.row_dimensions[jab_total_row].height = 26
    for c1_m, c2_m in ((3, 5), (8, 9), (11, 12)):
        dash_ws.merge_cells(start_row=jab_total_row, start_column=c1_m, end_row=jab_total_row, end_column=c2_m)

    dash_ws.cell(row=jab_total_row, column=2, value="-")
    dash_ws.cell(row=jab_total_row, column=3, value="TOTAL / RATA-RATA SEMUA JABATAN")
    dash_ws.cell(row=jab_total_row, column=6, value=f"{n_jab} Jabatan")
    dash_ws.cell(row=jab_total_row, column=7, value=f"=SUM(G{jab_start_row}:G{jab_end_row})")
    dash_ws.cell(row=jab_total_row, column=8, value=f"=SUM(H{jab_start_row}:H{jab_end_row})")
    dash_ws.cell(row=jab_total_row, column=10, value=f"=SUM(J{jab_start_row}:J{jab_end_row})")
    dash_ws.cell(row=jab_total_row, column=11, value=jabatan_totals["overall_gaji_range"])
    dash_ws.cell(row=jab_total_row, column=13, value=f"=MAX(M{jab_start_row}:M{jab_end_row})")
    dash_ws.cell(row=jab_total_row, column=14, value=jabatan_totals["overall_pct_toefl"])
    dash_ws.cell(row=jab_total_row, column=15, value=jabatan_totals["overall_pct_cert"])
    dash_ws.cell(row=jab_total_row, column=16, value=jabatan_totals["overall_pct_akred"])

    dash_ws.cell(row=jab_total_row, column=7).number_format = "#,##0"
    dash_ws.cell(row=jab_total_row, column=8).number_format = '#,##0" orang"'
    dash_ws.cell(row=jab_total_row, column=10).number_format = "0.0%"
    dash_ws.cell(row=jab_total_row, column=13).number_format = '"Rp "#,##0'
    dash_ws.cell(row=jab_total_row, column=14).number_format = "0.0%"
    dash_ws.cell(row=jab_total_row, column=15).number_format = "0.0%"
    dash_ws.cell(row=jab_total_row, column=16).number_format = "0.0%"

    for col_i in range(2, 17):
        cell = dash_ws.cell(row=jab_total_row, column=col_i)
        cell.fill = total_fill
        cell.border = total_border
        cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
        if col_i in (2, 6, 7, 10, 14, 15, 16):
            cell.alignment = Alignment(horizontal="center", vertical="center")
        elif col_i in (8, 13):
            cell.alignment = Alignment(horizontal="right", vertical="center")
        else:
            cell.alignment = Alignment(horizontal="left", vertical="center")

    # Grafik 6 & 7: Perbandingan Kuota & Gaji Maksimal per Nama Jabatan (di bawah Tabel 4)
    jab_chart_row = jab_total_row + 2
    jab_chart_end = min(jab_end_row, jab_start_row + 11)
    j_chart_height = max(8.2, min(n_jab, 12) * 0.65 + 2.5)

    c6 = BarChart()
    c6.type = "bar"
    c6.style = 10
    c6.grouping = "clustered"
    c6.title = "Kuota Kebutuhan per Nama Jabatan (Top 12)"
    c6.title.overlay = False
    c6.x_axis.title = None
    c6.y_axis.title = None
    c6.x_axis.delete = False
    c6.y_axis.delete = False
    c6.y_axis.number_format = "#,##0"
    c6.y_axis.sourceLinked = False
    c6.legend = None
    c6.width = 18.5
    c6.height = j_chart_height
    data6 = Reference(dash_ws, min_col=8, min_row=jab_header_row, max_row=jab_chart_end)
    cats6 = Reference(dash_ws, min_col=3, min_row=jab_start_row, max_row=jab_chart_end)
    c6.add_data(data6, titles_from_data=True)
    c6.set_categories(cats6)
    c6.dataLabels = make_label_list(show_val=True, num_fmt="#,##0")
    if c6.series:
        c6.series[0].graphicalProperties.solidFill = "6D28D9"
    dash_ws.add_chart(c6, f"B{jab_chart_row}")

    c7 = BarChart()
    c7.type = "bar"
    c7.style = 10
    c7.grouping = "clustered"
    c7.title = "Gaji Maksimal Lintas Instansi per Jabatan (Top 12)"
    c7.title.overlay = False
    c7.x_axis.title = None
    c7.y_axis.title = None
    c7.x_axis.delete = False
    c7.y_axis.delete = False
    c7.y_axis.number_format = "#,##0"
    c7.y_axis.sourceLinked = False
    c7.legend = None
    c7.width = 17.4
    c7.height = j_chart_height
    data7 = Reference(dash_ws, min_col=13, min_row=jab_header_row, max_row=jab_chart_end)
    cats7 = Reference(dash_ws, min_col=3, min_row=jab_start_row, max_row=jab_chart_end)
    c7.add_data(data7, titles_from_data=True)
    c7.set_categories(cats7)
    c7.dataLabels = make_label_list(show_val=True, num_fmt='"Rp "#,##0')
    if c7.series:
        c7.series[0].graphicalProperties.solidFill = "B45309"
    dash_ws.add_chart(c7, f"J{jab_chart_row}")


def evaluate_user_target(row_dict, meta, geo_filter):
    if not geo_filter:
        return False, 999
    scope = (geo_filter.get("scope") or "").strip().upper()
    tokens = geo_filter.get("tokens") or []
    if not scope and not tokens:
        return False, 999
    if meta.get("is_cek_pdf"):
        return False, 999

    if scope:
        if scope == "PUSAT" and meta["tingkat"] != "PUSAT":
            return False, 999
        if scope == "PEMPROV" and meta["tingkat"] != "PEMPROV":
            return False, 999
        if scope == "KAB-KOTA" and meta["tingkat"] != "KAB-KOTA":
            return False, 999
        if scope == "PROVINSI" and meta["tipe"] != "Daerah":
            return False, 999
        if scope == "PULAU" and meta["pulau"] == "Lainnya" and not tokens:
            return False, 999

    if not tokens:
        return True, 0

    inst_low = (row_dict.get("instansi") or "").lower()
    lok_low = (row_dict.get("lokasi") or "").lower()
    prov_low = meta["provinsi"].lower()
    pulau_low = meta["pulau"].lower()

    for idx, tok in enumerate(tokens):
        t_low = tok.lower().strip()
        if not t_low:
            continue
        if t_low in PULAU_ALIASES and meta["pulau"] == PULAU_ALIASES[t_low]:
            return True, idx
        if t_low in PROV_ALIASES and meta["provinsi"] == PROV_ALIASES[t_low]:
            return True, idx
        if t_low == pulau_low or t_low in pulau_low:
            return True, idx
        if t_low == prov_low or t_low in prov_low:
            return True, idx
        if t_low in lok_low or t_low in inst_low:
            return True, idx

    return False, 999



def extract_ikatan_dinas(syarat_json, jobdesc=""):
    texts = []
    if syarat_json:
        try:
            items = json.loads(syarat_json)
            texts = [clean_bkn_html(x.get("nama")) for x in items if isinstance(x, dict)]
        except json.JSONDecodeError:
            texts = [clean_bkn_html(syarat_json)]
    if jobdesc:
        texts.append(clean_bkn_html(jobdesc))
    combined = " \n ".join(texts).lower()
    m_yr = re.search(
        r"(?:tidak\s+(?:akan\s+)?(?:mengajukan\s+)?pindah|bersedia\s+mengabdi|ikatan\s+dinas)[^0-9\n]{0,55}?\b(\d{1,2})\s*(?:\([^)]+\))?\s*tahun\b",
        combined,
    )
    if m_yr:
        return f"Min. {m_yr.group(1)} Tahun"
    if re.search(r"\b(tidak\s+(?:akan\s+)?(?:mengajukan\s+)?pindah|bersedia\s+mengabdi|ikatan\s+dinas)\b", combined):
        return "Wajib Mengabdi (Cek PDF)"
    return "Min. 5 Tahun (PermenPANRB 18/2026)"


def extract_struktur_skb(syarat_json, jobdesc="", tipe_penempatan="Pusat"):
    texts = []
    if syarat_json:
        try:
            items = json.loads(syarat_json)
            texts = [clean_bkn_html(x.get("nama")) for x in items if isinstance(x, dict)]
        except json.JSONDecodeError:
            texts = [clean_bkn_html(syarat_json)]
    if jobdesc:
        texts.append(clean_bkn_html(jobdesc))
    combined = " \n ".join(texts).lower()

    non_cat = []
    if re.search(r"\bwawancara\b", combined):
        non_cat.append("Wawancara")
    if re.search(r"\b(psikotes|psikologi)\b", combined):
        non_cat.append("Psikotes")
    if re.search(r"\b(praktik\s+kerja|praktek\s+kerja|tes\s+keterampilan|uji\s+keterampilan|micro\s*teaching)\b", combined):
        non_cat.append("Praktik Kerja")
    if re.search(r"\b(tes\s+bahasa|toefl|ielts|bahasa\s+inggris)\b", combined):
        non_cat.append("Tes Bahasa")
    if re.search(r"\b(kesamaptaan|tes\s+fisik|lari|renang|pull\s*up)\b", combined):
        non_cat.append("Kesamaptaan")
    if re.search(r"\b(kesehatan\s+jiwa|mmpi|tes\s+kesehatan)\b", combined):
        non_cat.append("Tes Kesehatan/Jiwa")

    if non_cat:
        return "CAT BKN + " + ", ".join(non_cat)
    if tipe_penempatan == "Pusat":
        return "CAT BKN (Potensi Non-CAT Pusat)"
    return "CAT BKN (Dominan CAT Daerah)"


def compute_filter_alami_score(item):
    syarat_json = item.get("syarat_json")
    jobdesc = item.get("jobdesc") or ""
    butuh_str_int = int(item.get("butuh_str") or 0)
    has_toefl, has_cert, has_akred = classify_syarat_flags(syarat_json, butuh_str_int)

    score = 0
    if has_toefl:
        score += 1
    if has_cert:
        score += 1
    if has_akred:
        score += 1

    ipk_str = extract_ipk_minimal(syarat_json, jobdesc)
    max_ipk = 0.0
    for part in ipk_str.split("/"):
        p_clean = part.strip().replace(",", ".")
        try:
            max_ipk = max(max_ipk, float(p_clean))
        except ValueError:
            pass
    if max_ipk >= 3.25:
        score += 1

    usia_max = item.get("usia_max")
    kw = extract_syarat_keywords(syarat_json, butuh_str_int).lower()
    if (usia_max is not None and int(usia_max) < 35) or ("buta warna" in kw) or ("tinggi badan" in kw):
        score += 1

    return min(score, 5)


def build_optimalisasi_section(dash_ws, conn, pengadaan, global_ranked):
    if conn is None or not global_ranked:
        return

    target_keys = set()
    for it in global_ranked:
        inst = (it.get("instansi") or "").strip()
        jab = (it.get("nama_jabatan") or "").strip()
        pend = (it.get("nama_pendidikan") or "").strip()
        if inst and jab:
            target_keys.add((inst, jab, pend))

    if not target_keys:
        return

    sql = """
        SELECT
            instansi,
            nama_jabatan,
            COALESCE(nama_pendidikan, '') AS nama_pendidikan,
            UPPER(COALESCE(jenis_formasi, 'UMUM')) AS jenis_formasi,
            SUM(COALESCE(jumlah, 0)) AS total_kuota
        FROM formasi
        WHERE active = 1 AND UPPER(COALESCE(jenis_pengadaan, 'CPNS')) = UPPER(?)
        GROUP BY instansi, nama_jabatan, COALESCE(nama_pendidikan, ''), UPPER(COALESCE(jenis_formasi, 'UMUM'))
    """
    grouped_opt = defaultdict(lambda: {"umum": 0, "cumlaude": 0, "disabilitas": 0, "lainnya": 0})
    for r in conn.execute(sql, (pengadaan or "CPNS",)).fetchall():
        key = ((r["instansi"] or "").strip(), (r["nama_jabatan"] or "").strip(), (r["nama_pendidikan"] or "").strip())
        if key not in target_keys:
            continue
        jf = r["jenis_formasi"]
        q = int(r["total_kuota"] or 0)
        if "UMUM" in jf:
            grouped_opt[key]["umum"] += q
        elif "LULUSAN TERBAIK" in jf or "CUMLAUDE" in jf:
            grouped_opt[key]["cumlaude"] += q
        elif "DISABILITAS" in jf:
            grouped_opt[key]["disabilitas"] += q
        else:
            grouped_opt[key]["lainnya"] += q

    opt_rows = []
    for (inst, jab, pend), cnts in grouped_opt.items():
        khusus_tot = cnts["cumlaude"] + cnts["disabilitas"] + cnts["lainnya"]
        tot_all = cnts["umum"] + khusus_tot
        if tot_all <= 0:
            continue
        opt_rows.append({
            "instansi": inst,
            "jabatan": jab,
            "pendidikan": pend or "-",
            "umum": cnts["umum"],
            "cumlaude": cnts["cumlaude"],
            "disabilitas": cnts["disabilitas"],
            "lainnya": cnts["lainnya"],
            "total": tot_all,
            "khusus": khusus_tot,
        })

    if not opt_rows:
        return

    opt_rows.sort(key=lambda x: (-x["khusus"], -x["total"], x["instansi"], x["jabatan"]))
    display_rows = opt_rows[:20]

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
        value="6. PETA POTENSI OPTIMALISASI FORMASI (UMUM VS KEBUTUHAN KHUSUS — PASAL 40 PERMENPANRB 18/2026)",
    )
    t_cell.font = sec_font

    dash_ws.row_dimensions[hdr_r].height = 28
    for c1_m, c2_m in ((4, 6), (7, 9), (15, 16)):
        dash_ws.merge_cells(start_row=hdr_r, start_column=c1_m, end_row=hdr_r, end_column=c2_m)

    headers = [
        (2, "No."),
        (3, "Instansi"),
        (4, "Nama Jabatan"),
        (7, "Kualifikasi Pendidikan"),
        (10, "Umum"),
        (11, "Cum Laude"),
        (12, "Disabilitas"),
        (13, "Khusus Lain"),
        (14, "Total Unit"),
        (15, "Potensi Limpahan Kuota"),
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
        dash_ws.row_dimensions[r].height = 26
        for c1_m, c2_m in ((4, 6), (7, 9), (15, 16)):
            dash_ws.merge_cells(start_row=r, start_column=c1_m, end_row=r, end_column=c2_m)

        status_txt = (
            f"POTENSI LIMPAHAN (+{orow['khusus']} Khusus)"
            if orow["khusus"] > 0
            else "Murni Formasi Umum"
        )
        dash_ws.cell(row=r, column=2, value=idx).number_format = "#,##0"
        dash_ws.cell(row=r, column=3, value=orow["instansi"])
        dash_ws.cell(row=r, column=4, value=orow["jabatan"])
        dash_ws.cell(row=r, column=7, value=orow["pendidikan"])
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
                    color="15803D" if orow["khusus"] > 0 else "64748B",
                )
                if orow["khusus"] > 0:
                    cell.fill = PatternFill(fill_type="solid", fgColor="DCFCE7")
            elif col_i in (3, 14):
                cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            else:
                cell.font = Font(name="Calibri", size=10, color="1E293B")

            if col_i in (2, 10, 11, 12, 13, 14, 15):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)


def build_simulasi_sheet(wb, global_ranked, scrape_display, col_map_master):
    if "Simulasi Pilihan" in wb.sheetnames:
        del wb["Simulasi Pilihan"]
    sim_ws = wb.create_sheet(title="Simulasi Pilihan", index=2)
    sim_ws.views.sheetView[0].showGridLines = True

    add_sheet_nav_bar(
        sim_ws,
        8,
        f"SIMULASI 5 FORMASI INCARAN & KALKULATOR INTEGRASI NILAI (SKD 40% + SKB 60%)  |  Data Scrape: {scrape_display}",
    )

    widths = {"A": 3, "B": 30, "C": 26, "D": 26, "E": 26, "F": 26, "G": 26, "H": 28}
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

    # Helper daftar nomor baris valid di kolom Z untuk Data Validation dropdown
    sim_ws.column_dimensions["Z"].hidden = True
    for idx_r in range(n_master):
        sim_ws.cell(row=DATA_START_ROW + idx_r, column=26, value=DATA_START_ROW + idx_r)

    # Baris 5: Input Nomor Baris 'Semua Formasi' (default: Top 5 berdasar skor gabungan)
    ranked_by_score = sorted(
        enumerate(global_ranked, start=DATA_START_ROW),
        key=lambda pair: (-pair[1].get("_preview_score", 0.0), pair[0]),
    )
    default_rows = [pair[0] for pair in ranked_by_score[:5]]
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
        ("Estimasi Gaji", col_map_master["Estimasi Gaji"], "@", "Rentang penghasilan bulanan"),
        ("Batas Usia (Thn)", col_map_master["Batas Usia (Thn)"], '#,##0" thn"', "Maksimal usia pelamar"),
        ("Ikatan Dinas", col_map_master["Ikatan Dinas"], "@", "Durasi wajib mengabdi tanpa pindah"),
        ("Struktur SKB Terdeteksi", col_map_master["Struktur SKB Terdeteksi"], "@", "Komponen tes SKB (bobot 60%)"),
        ("Skor Filter Alami (0-5)", col_map_master["Skor Filter Alami (0-5)"], '0" / 5"', "Hambatan syarat administrasi"),
        ("Skor Peluang & Gaji (0-100)", col_map_master["Skor Peluang & Gaji (0-100)"], "0.0", "Indeks komposit gaji, kuota & prodi"),
    ]

    for offset, (label, m_col, num_fmt, hint) in enumerate(spec_rows):
        r = 6 + offset
        is_highlight = label == "Skor Peluang & Gaji (0-100)"
        r_fill = result_fill if is_highlight else (zebra_fill if offset % 2 == 1 else white_fill)
        sim_ws.row_dimensions[r].height = 28 if label in ("Lokasi Penempatan", "Struktur SKB Terdeteksi", "Jabatan") else 24

        c_lbl = sim_ws.cell(row=r, column=2, value=label)
        c_lbl.font = Font(name="Calibri", size=10, bold=True, color="5B21B6" if is_highlight else "0F172A")
        c_lbl.fill = r_fill
        c_lbl.border = thin_border
        c_lbl.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        for p_idx in range(5):
            col_let = get_column_letter(3 + p_idx)
            formula = f"=IFERROR(INDEX('Semua Formasi'!${m_col}${DATA_START_ROW}:${m_col}${last_master_r}, {col_let}$5 - {DATA_START_ROW - 1}), \"-\")"
            c_val = sim_ws.cell(row=r, column=3 + p_idx, value=formula)
            c_val.font = Font(
                name="Calibri",
                size=11 if is_highlight else 10,
                bold=is_highlight or label in ("Instansi", "Kuota Kebutuhan", "Tiket SKB (3x)", "Estimasi Gaji"),
                color="5B21B6" if is_highlight else "0F172A",
            )
            c_val.number_format = num_fmt
            c_val.fill = r_fill
            c_val.border = thin_border
            c_val.alignment = Alignment(
                horizontal="center" if num_fmt != "@" or label in ("Jenis Formasi", "Penempatan") else "left",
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


def append_advanced_analytics(wb, conn, pengadaan, global_ranked, scrape_display):
    if not global_ranked:
        return

    max_gaji_global = max(
        (int(x.get("gaji_max") or x.get("gaji_min") or 0) for x in global_ranked),
        default=1,
    ) or 1

    # Siapkan peta metadata per sheet (instansi sheets + Semua Formasi + Prioritas)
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
    new_cols = [
        ("Batas Usia (Thn)", 15),
        ("Ikatan Dinas", 26),
        ("Struktur SKB Terdeteksi", 30),
        ("Skor Filter Alami (0-5)", 18),
        ("Skor Peluang & Gaji (0-100)", 21),
    ]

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

        gaji_col = existing_headers.get("Estimasi Gaji", "H")
        tiket_col = existing_headers.get("Tiket SKB (3x)", "R")
        prodi_col = existing_headers.get("Jml Prodi", "S")

        # Unmerge row 1 nav bar agar lebar bar mengikuti kolom baru
        for rng in list(ws.merged_cells.ranges):
            if rng.min_row == 1 and rng.max_row == 1 and rng.min_col == 3:
                ws.unmerge_cells(str(rng))

        start_new_col = old_max_col + 1
        for idx_nc, (h_title, col_w) in enumerate(new_cols):
            c_idx = start_new_col + idx_nc
            c_let = get_column_letter(c_idx)
            ws.column_dimensions[c_let].width = col_w
            h_cell = ws.cell(row=header_row, column=c_idx, value=h_title)
            h_cell.font = header_font
            h_cell.fill = header_fill
            h_cell.border = header_border
            h_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            existing_headers[h_title] = c_let

        new_max_col = old_max_col + len(new_cols)
        new_last_let = get_column_letter(new_max_col)
        ws.merge_cells(start_row=1, start_column=3, end_row=1, end_column=new_max_col)
        ctx_fill = PatternFill(fill_type="solid", fgColor="F8FAFC")
        ctx_border = Border(bottom=Side(style="thin", color="CBD5E1"))
        for c_i in range(3, new_max_col + 1):
            c1_cell = ws.cell(row=1, column=c_i)
            c1_cell.fill = ctx_fill
            c1_cell.border = ctx_border

        last_data_r = DATA_START_ROW + len(s_items) - 1
        usia_let = existing_headers["Batas Usia (Thn)"]
        ikatan_let = existing_headers["Ikatan Dinas"]
        skb_let = existing_headers["Struktur SKB Terdeteksi"]
        filter_let = existing_headers["Skor Filter Alami (0-5)"]
        score_let = existing_headers["Skor Peluang & Gaji (0-100)"]

        max_tiket_sheet = max((int(it.get("jumlah") or 0) * 3 for it in s_items), default=1) or 1

        for idx_it, item in enumerate(s_items):
            r = DATA_START_ROW + idx_it
            u_max = item.get("usia_max")
            u_val = int(u_max) if u_max is not None else "-"
            ikatan_val = extract_ikatan_dinas(item.get("syarat_json"), item.get("jobdesc") or "")
            skb_val = extract_struktur_skb(
                item.get("syarat_json"),
                item.get("jobdesc") or "",
                item.get("_tipe_penempatan") or "Pusat",
            )
            f_score = compute_filter_alami_score(item)

            # Simpan preview score untuk default Simulasi Pilihan
            g_num = int(item.get("gaji_max") or item.get("gaji_min") or 0)
            t_num = int(item.get("jumlah") or 0) * 3
            p_num = max(len([p for p in str(item.get("nama_pendidikan") or "").split("|") if p.strip()]), 1)
            item["_preview_score"] = round(
                100.0 * (
                    0.40 * (g_num / max_gaji_global)
                    + 0.30 * (t_num / max_tiket_sheet)
                    + 0.20 * (1.0 / p_num)
                    + 0.10 * (f_score / 5.0)
                ),
                1,
            )

            score_formula = (
                f'=ROUND(100*('
                f'0.4*IFERROR(VALUE(TRIM(SUBSTITUTE(SUBSTITUTE(RIGHT(SUBSTITUTE({gaji_col}{r},"–",REPT(" ",100)),100),"Rp",""),".","")))/{max_gaji_global},0)'
                f'+0.3*IFERROR({tiket_col}{r}/MAX(${tiket_col}${DATA_START_ROW}:${tiket_col}${last_data_r}),0)'
                f'+0.2*IFERROR(1/MAX({prodi_col}{r},1),0)'
                f'+0.1*IFERROR({filter_let}{r}/5,0)),1)'
            )

            c_u = ws.cell(row=r, column=start_new_col, value=u_val)
            c_u.font = Font(name="Calibri", size=11, bold=True, color="B91C1C" if (isinstance(u_val, int) and u_val < 35) else "0F172A")
            if isinstance(u_val, int):
                c_u.number_format = '#,##0" thn"'
            c_u.alignment = Alignment(horizontal="center", vertical="center")
            c_u.border = row_border

            c_ik = ws.cell(row=r, column=start_new_col + 1, value=ikatan_val)
            c_ik.font = Font(name="Calibri", size=10, bold=("10" in ikatan_val), color="1E293B")
            c_ik.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c_ik.border = row_border

            c_sk = ws.cell(row=r, column=start_new_col + 2, value=skb_val)
            c_sk.font = Font(name="Calibri", size=10, bold=("+" in skb_val), color="0F766E" if "+" in skb_val else "334155")
            c_sk.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            c_sk.border = row_border

            c_fa = ws.cell(row=r, column=start_new_col + 3, value=f_score)
            c_fa.font = Font(name="Calibri", size=11, bold=True, color="15803D" if f_score >= 3 else "475569")
            c_fa.number_format = '0" / 5"'
            c_fa.alignment = Alignment(horizontal="center", vertical="center")
            c_fa.border = row_border

            c_sc = ws.cell(row=r, column=start_new_col + 4, value=score_formula)
            c_sc.font = Font(name="Calibri", size=11, bold=True, color="5B21B6")
            c_sc.number_format = "0.0"
            c_sc.alignment = Alignment(horizontal="center", vertical="center")
            c_sc.border = row_border

        # Conditional Formatting untuk Batas Usia (<35) dan Skor Peluang & Gaji
        ws.conditional_formatting.add(
            f"{usia_let}{DATA_START_ROW}:{usia_let}{last_data_r}",
            CellIsRule(operator="lessThan", formula=["35"], fill=PatternFill(fill_type="solid", fgColor="FEE2E2")),
        )
        ws.conditional_formatting.add(
            f"{score_let}{DATA_START_ROW}:{score_let}{last_data_r}",
            CellIsRule(operator="greaterThanOrEqual", formula=["65"], fill=PatternFill(fill_type="solid", fgColor="DCFCE7")),
        )
        ws.conditional_formatting.add(
            f"{score_let}{DATA_START_ROW}:{score_let}{last_data_r}",
            CellIsRule(operator="between", formula=["45", "64.9"], fill=PatternFill(fill_type="solid", fgColor="FEF9C3")),
        )

        ws.auto_filter.ref = f"A{header_row}:{new_last_let}{last_data_r}"

        if sname == "Semua Formasi":
            col_map_master = existing_headers

    # Bangun Section 6 (Peta Optimalisasi Pasal 40) di Dashboard & sheet Simulasi Pilihan
    if "Dashboard" in wb.sheetnames:
        build_optimalisasi_section(wb["Dashboard"], conn, pengadaan, global_ranked)
    if col_map_master:
        build_simulasi_sheet(wb, global_ranked, scrape_display, col_map_master)


def openpyxl_col_idx(col_letter):
    from openpyxl.utils import column_index_from_string
    return column_index_from_string(col_letter)


def export_to_excel(out_path, rows, filter_summary, scrape_display, export_display, geo_filter=None, conn=None, pengadaan="CPNS"):
    enriched_rows = []
    wilayah_agg = defaultdict(lambda: {"kuota": 0, "paket": 0, "tipe": "Daerah"})
    jab_agg = defaultdict(
        lambda: {
            "kuota": 0,
            "paket": 0,
            "instansi_set": set(),
            "gaji_mins": [],
            "gaji_maxs": [],
            "toefl_cnt": 0,
            "cert_cnt": 0,
            "akred_cnt": 0,
        }
    )

    all_gaji_mins = []
    all_gaji_maxs = []
    total_toefl_cnt = 0
    total_cert_cnt = 0
    total_akred_cnt = 0

    for r in rows:
        item = dict(r)
        geo = classify_geo_meta(item)
        wilayah_label = geo["wilayah"]
        tipe_label = geo["tipe"]
        item["_wilayah"] = wilayah_label
        item["_tipe_penempatan"] = tipe_label
        item["_pulau"] = geo["pulau"]
        item["_tingkat"] = geo["tingkat"]
        item["_is_madiun_raya"] = geo["is_madiun_raya"]
        item["_is_jatim"] = geo["is_jatim"]
        item["_is_pusat_jkt"] = geo["is_pusat_jkt"]
        item["_is_cek_pdf"] = geo["is_cek_pdf"]
        has_custom = bool(geo_filter and (geo_filter.get("scope") or geo_filter.get("tokens")))
        is_target, target_rank = evaluate_user_target(item, geo, geo_filter)
        item["_has_custom_geo"] = has_custom
        item["_is_user_target"] = is_target
        item["_target_rank"] = target_rank
        enriched_rows.append(item)

        kuota_val = int(item.get("jumlah") or 0)
        butuh_str_int = int(item.get("butuh_str") or 0)
        has_toefl, has_cert, has_akred = classify_syarat_flags(item.get("syarat_json"), butuh_str_int)

        wilayah_agg[wilayah_label]["kuota"] += kuota_val
        wilayah_agg[wilayah_label]["paket"] += 1
        wilayah_agg[wilayah_label]["tipe"] = tipe_label

        jab_name = (item.get("nama_jabatan") or "Tanpa Jabatan").strip()
        jrec = jab_agg[jab_name]
        jrec["kuota"] += kuota_val
        jrec["paket"] += 1
        if item.get("instansi"):
            jrec["instansi_set"].add(item["instansi"])

        gmin = item.get("gaji_min")
        gmax = item.get("gaji_max")
        if gmin is not None and int(gmin) > 0:
            jrec["gaji_mins"].append(int(gmin))
            all_gaji_mins.append(int(gmin))
        if gmax is not None and int(gmax) > 0:
            jrec["gaji_maxs"].append(int(gmax))
            all_gaji_maxs.append(int(gmax))

        if has_toefl:
            jrec["toefl_cnt"] += 1
            total_toefl_cnt += 1
        if has_cert:
            jrec["cert_cnt"] += 1
            total_cert_cnt += 1
        if has_akred:
            jrec["akred_cnt"] += 1
            total_akred_cnt += 1

    wilayah_infos = [
        {
            "wilayah": w_name,
            "tipe": stats["tipe"],
            "kuota": stats["kuota"],
            "paket": stats["paket"],
        }
        for w_name, stats in sorted(
            wilayah_agg.items(),
            key=lambda kv: (-kv[1]["kuota"], -kv[1]["paket"], kv[0]),
        )
    ]

    jabatan_infos = []
    for j_name, stats in sorted(
        jab_agg.items(),
        key=lambda kv: (
            -kv[1]["kuota"],
            -(max(kv[1]["gaji_maxs"]) if kv[1]["gaji_maxs"] else 0),
            -kv[1]["paket"],
            kv[0],
        ),
    ):
        j_min = min(stats["gaji_mins"]) if stats["gaji_mins"] else None
        j_max = max(stats["gaji_maxs"]) if stats["gaji_maxs"] else None
        pkt = max(stats["paket"], 1)
        jabatan_infos.append(
            {
                "jabatan": j_name,
                "instansi_count": len(stats["instansi_set"]),
                "paket": stats["paket"],
                "kuota": stats["kuota"],
                "gaji_range": format_gaji(j_min, j_max),
                "gaji_max": j_max or 0,
                "pct_toefl": stats["toefl_cnt"] / pkt,
                "pct_cert": stats["cert_cnt"] / pkt,
                "pct_akred": stats["akred_cnt"] / pkt,
            }
        )

    total_pkt = max(len(rows), 1)
    jabatan_totals = {
        "overall_gaji_range": format_gaji(
            min(all_gaji_mins) if all_gaji_mins else None,
            max(all_gaji_maxs) if all_gaji_maxs else None,
        ),
        "overall_pct_toefl": total_toefl_cnt / total_pkt,
        "overall_pct_cert": total_cert_cnt / total_pkt,
        "overall_pct_akred": total_akred_cnt / total_pkt,
    }

    grouped = defaultdict(list)
    for r in enriched_rows:
        grouped[r["instansi"] or "Tanpa Instansi"].append(r)

    sorted_instansi = sorted(
        grouped.items(),
        key=lambda kv: (
            -sum(int(x["jumlah"] or 0) for x in kv[1]),
            -max(int(x["gaji_max"] or 0) for x in kv[1]),
            kv[0],
        ),
    )

    wb = Workbook()
    wb.properties.description = f"Data Scrape BKN: {scrape_display} | {filter_summary}"

    dash_ws = wb.active
    dash_ws.title = "Dashboard"
    master_ws = wb.create_sheet(title="Semua Formasi")

    used_names = {"dashboard", "semua formasi"}
    thin_side = Side(style="thin", color="D9D9D9")
    header_border = Border(bottom=Side(style="medium", color="808080"))
    row_border = Border(bottom=thin_side, right=thin_side)

    header_font = Font(name="Calibri", size=11, bold=True)
    header_fill = PatternFill(fill_type="solid", fgColor="F2F2F2")
    jabatan_font = Font(name="Calibri", size=13, bold=True)
    bold_font = Font(name="Calibri", size=11, bold=True)
    pusat_font = Font(name="Calibri", size=10, bold=True, color="1D4ED8")
    daerah_font = Font(name="Calibri", size=10, bold=True, color="B45309")
    str_yes_font = Font(name="Calibri", size=11, bold=True, color="B91C1C")
    keyword_font = Font(name="Calibri", size=10, bold=True, color="0F766E")
    ipk_font = Font(name="Calibri", size=11, bold=True, color="5B21B6")
    link_font = Font(name="Calibri", size=10, bold=True, underline="single", color="1D4ED8")
    regular_font = Font(name="Calibri", size=11, bold=False)

    sheet_infos = []
    all_linked_items = []
    inst_header_row = DATA_START_ROW - 1

    cekpdf_font = Font(name="Calibri", size=10, bold=True, color="92400E")
    for instansi, items in sorted_instansi:
        items_sorted = sorted(
            items,
            key=lambda x: (
                0 if x.get("rasio") is not None else 1,
                float(x["rasio"]) if x.get("rasio") is not None else 999999999.0,
                -int(x["gaji_max"] or 0),
                -int(x["gaji_min"] or 0),
                -int(x["jumlah"] or 0),
                x["nama_jabatan"] or "",
                x["lokasi"] or "",
            ),
        )
        sname = safe_sheet_name(instansi, used_names)
        ws = wb.create_sheet(title=sname)
        ws.views.sheetView[0].showGridLines = True
        ws.freeze_panes = f"A{DATA_START_ROW}"

        add_sheet_nav_bar(
            ws,
            len(INSTANSI_HEADERS),
            f"INSTANSI: {instansi}  |  Data Scrape BKN: {scrape_display}",
        )

        ws.row_dimensions[inst_header_row].height = 26
        for col_idx, h_text in enumerate(INSTANSI_HEADERS, start=1):
            cell = ws.cell(row=inst_header_row, column=col_idx, value=h_text)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = header_border
            cell.alignment = Alignment(
                horizontal="center" if col_idx in (3, 4, 11, 12, 14) else "left",
                vertical="center",
                wrap_text=True,
            )
            ws.column_dimensions[get_column_letter(col_idx)].width = INSTANSI_COL_WIDTHS[col_idx - 1]

        for row_idx, item in enumerate(items_sorted, start=DATA_START_ROW):
            jumlah_int = int(item["jumlah"] or 0)
            pelamar_val = item.get("jumlah_pelamar")
            rasio_val = item.get("rasio")
            butuh_str_int = int(item.get("butuh_str") or 0)
            str_label = "Ya" if butuh_str_int == 1 else "Tidak"
            keywords_label = extract_syarat_keywords(item.get("syarat_json"), butuh_str_int)
            ipk_label = extract_ipk_minimal(item.get("syarat_json"), item.get("jobdesc"))
            urls = extract_announcement_urls(item.get("syarat_json"), item.get("jobdesc"), item.get("instansi", ""))
            url_display = "\n".join(urls) if urls else "-"
            wilayah_label = item["_wilayah"]
            tipe_label = item["_tipe_penempatan"]

            row_vals = [
                item["nama_jabatan"] or "-",
                jumlah_int,
                int(pelamar_val) if pelamar_val is not None else "-",
                format_rasio_label(rasio_val),
                format_usia(item["usia_min"], item["usia_max"]),
                item["jenis_formasi"] or "-",
                format_gaji(item["gaji_min"], item["gaji_max"]),
                item["lokasi"] or "-",
                item["nama_pendidikan"] or "-",
                wilayah_label,
                tipe_label,
                str_label,
                keywords_label,
                ipk_label,
                url_display,
                clean_bkn_html(item.get("jobdesc")),
                format_persyaratan(item["syarat_json"]),
            ]
            ws.append(row_vals)
            ws.row_dimensions[row_idx].height = estimate_row_height(row_vals, INSTANSI_COL_WIDTHS)

            for col_idx in range(1, len(INSTANSI_HEADERS) + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.border = row_border
                if col_idx == 1:
                    cell.font = jabatan_font
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                elif col_idx == 2:
                    cell.font = bold_font
                    cell.number_format = '#,##0" orang"'
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                elif col_idx == 3:
                    cell.font = bold_font if pelamar_val is not None else Font(name="Calibri", size=11, color="64748B")
                    if pelamar_val is not None:
                        cell.number_format = '#,##0" pelamar"'
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                elif col_idx == 4:
                    cell.font = get_rasio_font(rasio_val)
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                elif col_idx in (5, 6, 7, 10):
                    cell.font = bold_font
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                elif col_idx == 11:
                    cell.font = pusat_font if tipe_label == "Pusat" else (cekpdf_font if tipe_label == "Cek PDF" else daerah_font)
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                elif col_idx == 12:
                    cell.font = str_yes_font if str_label == "Ya" else regular_font
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                elif col_idx == 13:
                    cell.font = keyword_font if keywords_label != "-" else regular_font
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                elif col_idx == 14:
                    cell.font = ipk_font if ipk_label != "-" else regular_font
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                elif col_idx == 15:
                    if urls:
                        cell.hyperlink = urls[0]
                        cell.font = link_font
                    else:
                        cell.font = regular_font
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                else:
                    cell.font = regular_font
                    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                if item.get("_is_jatim"):
                    cell.fill = PatternFill(fill_type="solid", fgColor="ECFDF5")
                elif item.get("_is_pusat_jkt"):
                    cell.fill = PatternFill(fill_type="solid", fgColor="EFF6FF")
                elif item.get("_is_cek_pdf"):
                    cell.fill = PatternFill(fill_type="solid", fgColor="FEF3C7")

            item_copy = dict(item)
            item_copy["_sheet_name"] = sname
            item_copy["_sheet_row"] = row_idx
            all_linked_items.append(item_copy)

        last_inst_row = DATA_START_ROW + len(items_sorted) - 1
        ws.auto_filter.ref = f"A{inst_header_row}:Q{last_inst_row}"
        sheet_infos.append(
            {
                "instansi": instansi,
                "sheet_name": sname,
                "row_count": len(items_sorted),
                "max_gaji": max((int(x.get("gaji_max") or x.get("gaji_min") or 0) for x in items_sorted), default=0),
            }
        )

    global_ranked = sorted(
        all_linked_items,
        key=lambda x: (
            0 if x.get("rasio") is not None else 1,
            float(x["rasio"]) if x.get("rasio") is not None else 999999999.0,
            -int(x["gaji_max"] or 0),
            -int(x["gaji_min"] or 0),
            -int(x["jumlah"] or 0),
            x["instansi"] or "",
            x["nama_jabatan"] or "",
        ),
    )
    build_master_sheet(master_ws, global_ranked, scrape_display)

    has_custom_geo = bool(geo_filter and (geo_filter.get("scope") or geo_filter.get("tokens")))
    priority_items = [x for x in global_ranked if x.get("_is_user_target")] if has_custom_geo else []
    priority_items.sort(
        key=lambda x: (
            int(x.get("_target_rank", 999)),
            0 if x.get("rasio") is not None else 1,
            float(x["rasio"]) if x.get("rasio") is not None else 999999999.0,
            -int(x["gaji_max"] or 0),
            -int(x["gaji_min"] or 0),
            -int(x["jumlah"] or 0),
            x["instansi"] or "",
        )
    )
    priority_tab_name = ""
    if priority_items:
        label_parts = []
        if geo_filter.get("scope"):
            label_parts.append(geo_filter["scope"])
        if geo_filter.get("tokens"):
            label_parts.append(", ".join(geo_filter["tokens"]))
        target_label = " - ".join(label_parts) if label_parts else "Pilihan"
        priority_tab_name = safe_sheet_name(f"Prioritas - {target_label}", used_names)
        prio_ws = wb.create_sheet(title=priority_tab_name, index=2)
        build_master_sheet(
            prio_ws,
            priority_items,
            scrape_display,
            banner_title=f"TAB PRIORITAS PILIHAN: {target_label.upper()}",
        )

    build_dashboard(
        wb,
        dash_ws,
        sheet_infos,
        global_ranked,
        wilayah_infos,
        jabatan_infos,
        jabatan_totals,
        filter_summary,
        scrape_display,
        export_display,
    )
    from ig_bkn_stats import append_ig_bkn_to_dashboard
    append_ig_bkn_to_dashboard(wb)
    append_advanced_analytics(wb, conn, pengadaan, global_ranked, scrape_display)
    wb.save(out_path)
    return len(grouped), len(rows), len(wilayah_infos), len(jabatan_infos), priority_tab_name


def main():
    parser = argparse.ArgumentParser(description="Ekspor formasi CPNS SQLite ke Excel lengkap dengan Dashboard")
    parser.add_argument("--db", default="data/pemantau.db", help="Path database SQLite")
    parser.add_argument("--pengadaan", default="CPNS", help="Jenis pengadaan (default: CPNS)")
    parser.add_argument("--out", default="", help="Nama file output .xlsx opsional")
    args = parser.parse_args()

    db_file = Path(args.db)
    if not db_file.exists():
        raise SystemExit(f"Database tidak ditemukan di: {db_file}")

    conn = sqlite3.connect(str(db_file))
    conn.row_factory = sqlite3.Row
    conn.create_function("EDU_EXACT_MATCH", 2, edu_exact_match)

    try:
        scrape_display, scrape_file_tag = get_scrape_timestamps(conn, db_file)
        export_display = datetime.now(WIB).strftime("%d %b %Y %H:%M WIB")

        print("=== FILTER EKSPOR FORMASI CPNS KE EXCEL ===")
        print(f"Data Scrape BKN Terakhir : {scrape_display}\n")

        instansi = prompt_optional("1. Nama Instansi")
        jabatan = prompt_optional("2. Nama Jabatan")
        print("   Pilihan 3a (Tingkat Pemerintahan): PUSAT | PEMPROV | KAB-KOTA | PROVINSI | PULAU (Enter = Semua)")
        geo_scope = prompt_optional("3a. Tingkat Pemerintahan")
        geo_area = prompt_optional("3b. Nama Pulau / Provinsi / Kab-Kota (pisah koma, mis. Jawa Timur, Ponorogo, Jakarta)")
        if geo_scope.strip().upper() == "PULAU" and not geo_area.strip():
            geo_area = prompt_required("    Masukkan Nama Pulau (mis. Jawa, Sumatera, Kalimantan, Sulawesi, Bali, Maluku, Papua)")
        geo_filter = parse_geo_filter(geo_scope, geo_area)
        lokasi = ""

        avail_jenis = get_available_jenis_formasi(conn, args.pengadaan)
        if avail_jenis:
            print(f"   Pilihan Jenis Formasi tersedia: {', '.join(avail_jenis)}")
            print("   (Bisa gabung lebih dari satu pakai koma, contoh: UMUM, LULUSAN TERBAIK)")
        raw_jenis = prompt_required("4. Jenis Formasi")
        jenis_list = parse_jenis_formasi_list(raw_jenis)

        raw_edu = prompt_required("5. Nama Pendidikan (bisa gabung pakai koma, mis. S-1 Sistem Informasi)")
        edu_list = parse_edu_list(raw_edu)
        resolved_edu_terms = resolve_edu_terms(
            conn, args.pengadaan, instansi, jabatan, lokasi, jenis_list, edu_list
        )
        raw_rows = (
            fetch_rows(conn, args.pengadaan, instansi, jabatan, lokasi, jenis_list, resolved_edu_terms)
            if resolved_edu_terms
            else []
        )
        rows = [r for r in raw_rows if match_geo_filter(r, geo_filter)]
        fallback_note = ""

        if not rows:
            fallback_rows = []
            fallback_desc = ""

            # Tahap 1: Jika jurusan ada di DB tapi kosong di wilayah/lingkup pilihan, perluas wilayah
            if raw_rows and (geo_filter["scope"] or geo_filter["tokens"]):
                inferred_provs = set()
                for tok in geo_filter["tokens"]:
                    t_low = tok.lower().strip()
                    if t_low in CITY_TO_PROVINCE:
                        inferred_provs.add(CITY_TO_PROVINCE[t_low])
                    elif t_low in PROV_ALIASES:
                        inferred_provs.add(PROV_ALIASES[t_low])

                prov_rows = []
                if inferred_provs:
                    prov_rows = [
                        r for r in raw_rows
                        if classify_geo_meta(r)["provinsi"] in inferred_provs
                    ]

                if prov_rows:
                    fallback_rows = prov_rows
                    prov_label = ", ".join(sorted(inferred_provs))
                    fallback_desc = f"Perluasan Wilayah ke Provinsi {prov_label} ({len(prov_rows)} formasi)"
                else:
                    fallback_rows = raw_rows
                    fallback_desc = f"Perluasan Wilayah ke Seluruh Indonesia / Nasional ({len(raw_rows)} formasi)"

            # Tahap 2: Jika masih kosong, perluas rumpun prodi satu strata secara nasional
            if not fallback_rows:
                all_terms = get_unique_pendidikan_terms(conn, args.pengadaan, jenis_list)
                target_stratas = {
                    extract_strata(normalize_edu_text(e))
                    for e in edu_list
                    if extract_strata(normalize_edu_text(e))
                }
                raw_words = [
                    w for e in edu_list
                    for w in re.findall(r"[a-z0-9]+", strip_strata_prefix(normalize_edu_text(e)))
                    if len(w) >= 4 and w not in ("ilmu", "studi", "program")
                ]
                broad_terms = []
                for cand in all_terms:
                    c_norm = normalize_edu_text(cand)
                    c_strata = extract_strata(c_norm)
                    if target_stratas and c_strata not in target_stratas:
                        continue
                    if any(w in c_norm for w in raw_words):
                        broad_terms.append(cand)

                if broad_terms:
                    broad_rows = fetch_rows(conn, args.pengadaan, "", "", "", jenis_list, broad_terms[:25])
                    if broad_rows:
                        fallback_rows = broad_rows
                        fallback_desc = (
                            f"Perluasan Rumpun Jurusan ({len(broad_terms)} prodi serumpun) & Nasional "
                            f"({len(broad_rows)} formasi)"
                        )

            if not fallback_rows:
                raise SystemExit("\nTidak ada data formasi yang cocok bahkan setelah perluasan filter nasional.")

            inst_alt_cnt = len({r.get("instansi") for r in fallback_rows if r.get("instansi")})
            print("\n[INFO] Kombinasi filter awal menghasilkan 0 formasi.")
            print(f"       Alternatif ditemukan: {fallback_desc} di {inst_alt_cnt} instansi.")
            while True:
                ans = input("       Tetap ekspor hasil alternatif ini ke Excel? [y/n]: ").strip().lower()
                if ans in ("y", "yes", "ya"):
                    rows = fallback_rows
                    fallback_note = fallback_desc
                    break
                if ans in ("n", "no", "tidak", "t"):
                    raise SystemExit("Ekspor dibatalkan.")
                print("       Ketik 'y' untuk tetap ekspor atau 'n' untuk batal.")

        jenis_joined_label = ", ".join(jenis_list)
        out_path = args.out
        if not out_path:
            geo_parts = []
            if fallback_note:
                if "Provinsi " in fallback_note:
                    prov_part = fallback_note.split("Provinsi ", 1)[1].split(" (", 1)[0]
                    geo_parts.append(f"ALT_{prov_part}")
                elif "Nasional" in fallback_note:
                    geo_parts.append("ALT_NASIONAL")
                else:
                    geo_parts.append("ALT")
            else:
                if geo_filter["scope"]:
                    geo_parts.append(geo_filter["scope"])
                if geo_filter["tokens"]:
                    geo_parts.append("_".join(geo_filter["tokens"]))
            geo_tag = safe_filename_part("_".join(geo_parts), 35) if geo_parts else "NASIONAL"

            extra_parts = []
            if instansi:
                extra_parts.append(safe_filename_part(instansi, 20))
            if jabatan:
                extra_parts.append(safe_filename_part(jabatan, 20))
            extra_tag = ("_" + "_".join(extra_parts)) if extra_parts else ""

            out_path = (
                f"FORMASI_{safe_filename_part(args.pengadaan, 20)}_"
                f"{safe_filename_part('_'.join(jenis_list), 30)}_"
                f"{safe_filename_part(raw_edu, 30)}_"
                f"{geo_tag}{extra_tag}_"
                f"SCRAPE_{scrape_file_tag}.xlsx"
            )

        filter_parts = [
            f"Pengadaan: {args.pengadaan}",
            f"Formasi: {jenis_joined_label}",
            f"Pendidikan: {raw_edu}",
        ]
        if instansi:
            filter_parts.append(f"Instansi: {instansi}")
        if jabatan:
            filter_parts.append(f"Jabatan: {jabatan}")
        if geo_filter["scope"]:
            filter_parts.append(f"Lingkup: {geo_filter['scope']}")
        if geo_filter["tokens"]:
            filter_parts.append(f"Wilayah: {', '.join(geo_filter['tokens'])}")
        if fallback_note:
            filter_parts.append(f"Alternatif: {fallback_note}")

        active_geo_for_tab = None if fallback_note else geo_filter
        instansi_count, total_rows, wilayah_count, jabatan_count, priority_tab_name = export_to_excel(
            out_path,
            rows,
            " | ".join(filter_parts),
            scrape_display,
            export_display,
            geo_filter=active_geo_for_tab,
            conn=conn,
            pengadaan=args.pengadaan,
        )

        # Auto-archive file FORMASI_*.xlsx lama ke exports/archive/ (sisakan 4 file terbaru)
        import shutil
        import subprocess
        cur_resolved = Path(out_path).resolve()
        root_dir = Path(".").resolve()
        archive_dir = root_dir / "exports" / "archive"
        old_files = [
            p for p in root_dir.glob("FORMASI_*.xlsx")
            if p.is_file() and not p.name.startswith("~$") and p.resolve() != cur_resolved
        ]
        old_files.sort(key=lambda p: p.stat().st_mtime, reverse=True)
        moved_count = 0
        for stale in old_files[3:]:
            try:
                archive_dir.mkdir(parents=True, exist_ok=True)
                dest = archive_dir / stale.name
                if dest.exists():
                    dest.unlink()
                shutil.move(str(stale), str(dest))
                moved_count += 1
            except OSError:
                pass

        print(
            f"\nBerhasil mengekspor {total_rows} formasi dari {instansi_count} instansi "
            f"({wilayah_count} wilayah, {jabatan_count} jenis jabatan) ke: {out_path}"
        )
        prio_label = f", {priority_tab_name}" if priority_tab_name else ""
        print(f"Tab tersedia       : Dashboard, Semua Formasi, Simulasi Pilihan{prio_label}, + {instansi_count} sheet instansi")
        print(f"Tanggal Scrape BKN : {scrape_display}")
        if moved_count:
            print(f"Arsip Otomatis     : {moved_count} file Excel lama dipindahkan ke exports/archive/")
        print(f"Buka di Excel      : explorer.exe {out_path}")

        while True:
            open_ans = input("Langsung buka di Excel? [y/n]: ").strip().lower()
            if open_ans in ("y", "yes", "ya"):
                try:
                    subprocess.Popen(["explorer.exe", str(out_path)])
                    print(f"Membuka {out_path} di Excel...")
                except Exception as exc:
                    print(f"Gagal membuka otomatis ({exc}). Jalankan manual: explorer.exe {out_path}")
                break
            if open_ans in ("n", "no", "tidak", "t", ""):
                break
            print("Ketik 'y' untuk langsung buka di Excel atau 'n' (Enter) untuk selesai.")
    finally:
        conn.close()


if __name__ == "__main__":
    main()
