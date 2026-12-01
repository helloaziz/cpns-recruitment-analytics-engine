#!/usr/bin/env bash
cd "$(dirname "$0")"

echo "=== 1/2: MENARIK DATA TERBARU DARI API BKN ==="
if ! python3 -m pemantau --once "$@"; then
    echo "[WARN] Unduh API BKN gagal (maintenance atau endpoint berubah)."
    echo "       Melanjutkan ekspor Excel dari snapshot database lokal terakhir..."
fi

echo ""
echo "=== 2/2: EKSPOR DATA KE EXCEL ==="
python3 scripts/export_excel.py
