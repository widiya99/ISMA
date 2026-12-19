"""Pembaca laporan penjualan fasilitas belajar LTQ format PDF.

Format yang ditangani (contoh: Laporan_Fasilitas_Belajar_LTQ_KARAMAT_15-21_NOV.pdf,
juga Cibatu / Cikembar / Citamiang periode 15-11-2026 s/d 21-11-2026):

- Judul "LAPORAN PENJUALAN FASILITAS BELAJAR" + periode "Tanggal : ... s/d ...".
- Tabel transaksi berbingkai dengan kolom:
  No | No Transaksi | Tanggal | Tgl Transfer | Petugas | Nama Santri |
  Nama Item | Qty | Harga Satuan | Subtotal | Ket
  Tanggal ditulis "15 - 11 - 2026", Qty "1 pcs", nominal pemisah ribuan
  koma ("8,000"), Ket "Tunai"/"Transfer", Tgl Transfer "-" untuk tunai.
  Baris terakhir tabel ini adalah GRAND TOTAL.
- Tabel ringkasan kedua: No | Nama Item | Total Qty | Tunai | Transfer |
  Total, diakhiri TOTAL KESELURUHAN. Tabel ini BUKAN transaksi — hanya
  dipakai untuk cek silang total, tidak ikut diproses.
- Nama cabang tidak tertulis di isi PDF (hanya di nama file), jadi cabang
  tetap dipilih user di menu seperti sebelumnya.

Tabel dibaca berdasarkan garis bingkainya (pdfplumber), bukan dari teks
mentah, supaya batas kolom Petugas / Nama Santri / Nama Item yang sama-sama
berisi nama multi-kata tidak tertukar.
"""

import re

import pandas as pd

TRANSACTION_HEADERS = [
    "No", "No Transaksi", "Tanggal", "Tgl Transfer", "Petugas",
    "Nama Santri", "Nama Item", "Qty", "Harga Satuan", "Subtotal", "Ket",
]


def _clean_cell(value):
    if value is None:
        return None
    text = re.sub(r"\s+", " ", str(value)).strip()
    return text or None


def _parse_nominal(value):
    """'8,000' / '8.000' / 8000 -> 8000.0 ; kosong/'-' -> None."""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = re.sub(r"[^0-9]", "", str(value))
    return float(text) if text else None


def _is_transaction_header(row) -> bool:
    cells = [(_clean_cell(c) or "").lower() for c in row]
    return "no transaksi" in cells and "nama item" in cells and "subtotal" in cells


def _is_summary_header(row) -> bool:
    cells = [(_clean_cell(c) or "").lower() for c in row]
    return "total qty" in cells and "tunai" in cells and "transfer" in cells


def build_dataframe(tables, page_texts=None):
    """Susun DataFrame transaksi dari tabel-tabel hasil ekstrak PDF.

    tables     : list tabel (list of list of str/None) dari semua halaman,
                 urut sesuai kemunculannya di PDF.
    page_texts : teks tiap halaman (untuk mengambil periode laporan).

    Mengembalikan (data, meta). data kolomnya sama persis dengan header
    tabel transaksi di PDF, supaya alur menu LTQ sesudahnya tidak berubah.
    """
    rows = []
    meta = {}
    seen_transaction_table = False

    for table in tables:
        if not table:
            continue
        if _is_transaction_header(table[0]):
            seen_transaction_table = True
            body = table[1:]
        elif _is_summary_header(table[0]):
            # Tabel ringkasan: ambil TOTAL KESELURUHAN untuk cek silang saja.
            for row in table[1:]:
                if row and (_clean_cell(row[0]) or "").upper().startswith("TOTAL KESELURUHAN"):
                    meta["total_keseluruhan"] = _parse_nominal(row[-1])
                    if len(row) >= 6:
                        meta["total_tunai"] = _parse_nominal(row[3])
                        meta["total_transfer"] = _parse_nominal(row[4])
            continue
        elif seen_transaction_table and len(table[0]) == len(TRANSACTION_HEADERS):
            # Lanjutan tabel transaksi di halaman berikutnya tanpa header.
            body = table
        else:
            continue

        for row in body:
            cells = [_clean_cell(c) for c in row]
            if not any(cells):
                continue
            label = (cells[0] or "").upper()
            if label.startswith("GRAND TOTAL"):
                # Nominal grand total ada di kolom Subtotal.
                meta["grand_total"] = _parse_nominal(
                    cells[TRANSACTION_HEADERS.index("Subtotal")]
                    if len(cells) > TRANSACTION_HEADERS.index("Subtotal") else None
                )
                continue
            if not (cells[0] and cells[0].isdigit()):
                continue
            # Samakan jumlah kolom dengan header (jaga-jaga sel gabungan).
            cells = (cells + [None] * len(TRANSACTION_HEADERS))[:len(TRANSACTION_HEADERS)]
            record = dict(zip(TRANSACTION_HEADERS, cells))
            # "15 - 11 - 2026" -> "15-11-2026" supaya terbaca sebagai tanggal.
            if record["Tanggal"]:
                record["Tanggal"] = re.sub(r"\s*-\s*", "-", record["Tanggal"])
            if record["Tgl Transfer"] == "-":
                record["Tgl Transfer"] = None
            rows.append(record)

    if not rows:
        raise ValueError(
            "Tidak menemukan tabel transaksi (kolom 'No Transaksi', 'Nama Item', "
            "'Subtotal') di PDF ini. Pastikan file-nya laporan penjualan "
            "fasilitas belajar LTQ, bukan hasil scan/foto."
        )

    data = pd.DataFrame(rows, columns=TRANSACTION_HEADERS)

    for text in page_texts or []:
        m = re.search(r"Tanggal\s*:\s*(\d{2}-\d{2}-\d{4})\s*s/d\s*(\d{2}-\d{2}-\d{4})", text or "")
        if m:
            meta["periode"] = f"{m.group(1)} s/d {m.group(2)}"
            break

    meta["jumlah_baris"] = len(data)
    meta["total_subtotal"] = float(
        data["Subtotal"].apply(lambda v: _parse_nominal(v) or 0).sum()
    )
    return data, meta


def parse_laporan_ltq_pdf(uploaded):
    """Baca file PDF laporan fasilitas belajar LTQ -> (data, meta)."""
    try:
        import pdfplumber
    except ImportError as e:
        raise ValueError(
            "Library pdfplumber belum terpasang, jadi PDF belum bisa dibaca. "
            "Pasang dulu dengan: pip install pdfplumber"
        ) from e

    try:
        with pdfplumber.open(uploaded) as pdf:
            tables, page_texts = [], []
            for page in pdf.pages:
                tables.extend(page.extract_tables() or [])
                page_texts.append(page.extract_text() or "")
    except Exception as e:
        raise ValueError(f"Gagal membaca PDF: {e}") from e

    return build_dataframe(tables, page_texts)
