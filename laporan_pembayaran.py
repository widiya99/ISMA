"""Pembaca laporan pembayaran ISMA (format baru, contoh: SDIT.xlsx).

Format yang ditangani (berdasarkan file SDIT.xlsx, laporan SDIT Qu At-Tartil
periode 01-11-2026 s.d. 30-11-2026):

- Baris 1-4 : info laporan (Sekolah / Periode / Kelas / Tanggal).
- Baris 6   : header kolom
              No | No Ref | Tgl | Siswa | NIS | Angkatan | Periode | Kelas |
              Bulan | Buku | PKBM | DKS | SPP | IP | DB | Metode |
              Akun Bank | Tgl Transfer | Total
              (kolom Angkatan & Kelas adalah kolom baru; urutan kolom tidak
              diasumsikan tetap — kolom dicari berdasarkan namanya.)
- Baris data: 1 transaksi bisa terdiri dari beberapa baris. Baris pertama
              berisi No/No Ref/Tgl/Siswa/dst, baris lanjutannya hanya berisi
              Bulan + nominal produk (misal SPP beberapa bulan sekaligus).
              Kolom header transaksi di-forward-fill HANYA di dalam grup
              transaksi yang sama, kolom Bulan & nominal produk tidak.
- Di bawah data ada blok ringkasan (Jenis Tagihan / Cash / Transfer / Total,
  subtotal per Akun Bank, Total Pembayaran). Blok ini BUKAN transaksi dan
  harus dibuang, kalau tidak nominal ringkasannya bisa ikut terproses.
- Di kanan kolom Total bisa ada kolom catatan tanpa header (misal catatan
  manual "SPP JULI 45000"). Kolom tanpa nama header diabaikan — selain
  bukan data transaksi, kolom-kolom itu membuat nama kolom duplikat (NaN)
  yang bisa membuat preview tabel di Streamlit error.
- Nilai placeholder "-" / " - " (Akun Bank & Tgl Transfer untuk cash)
  dinormalisasi menjadi kosong.
- Bulan ditulis teks "MM-YYYY" (misal "11-2026"), Tgl & Tgl Transfer teks
  "DD-MM-YYYY". Keduanya juga diterima kalau tersimpan sebagai tanggal
  Excel / format ISO, lalu dinormalisasi ke format teks di atas.
- NIS & No Ref dinormalisasi jadi teks bersih (tanpa akhiran ".0" kalau
  tersimpan sebagai angka).
"""

import re
from datetime import datetime

import pandas as pd

# Kolom nominal produk yang dikenal di laporan pembayaran. Kolom yang tidak
# ada di file tertentu otomatis dilewati.
PRODUCT_COLUMNS = [
    "Buku", "PKBM", "DKS", "SPP", "IP", "DB", "MRTL", "DU",
    "Kesehatan", "LKS", "PF", "PPS", "SPA", "SRGM", "PERFAS", "SEWA",
]

# Kolom milik header transaksi: kosong di baris lanjutan, jadi diisi dari
# baris pertama transaksi yang sama. Bulan & nominal produk SENGAJA tidak
# masuk daftar ini karena isinya memang beda di tiap baris lanjutan.
HEADER_FIELDS = [
    "No", "No Ref", "Tgl", "Siswa", "NIS", "Angkatan", "Periode", "Kelas",
    "Metode", "Akun Bank", "Tgl Transfer",
]

# Label awal blok ringkasan di bawah data transaksi.
SUMMARY_LABELS = {"JENIS TAGIHAN", "AKUN BANK", "TOTAL PEMBAYARAN"}


def normalize(s) -> str:
    s = str(s).upper()
    s = re.sub(r"[^A-Z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def find_column(df: pd.DataFrame, candidates: list):
    """Cari kolom berdasarkan nama (exact dulu, baru substring).

    Pencocokan substring dua arah dibatasi supaya kolom pendek tidak
    nyangkut ke kolom lain, misal kandidat "Jenis" tidak boleh cocok
    dengan kolom "NIS" hanya karena "NIS" ada di dalam kata "JENIS".
    """
    cols_norm = {normalize(c): c for c in df.columns}
    for cand in candidates:
        cand_n = normalize(cand)
        if cand_n in cols_norm:
            return cols_norm[cand_n]
    for cand in candidates:
        cand_n = normalize(cand)
        for cn, orig in cols_norm.items():
            if cand_n in cn or (len(cn) >= 4 and cn in cand_n):
                return orig
    return None


def clean_id(value) -> str:
    """NIS / No Ref -> teks bersih, misal 240408001.0 -> '240408001'."""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip()
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".")[0]
    return text


def parse_nominal(value):
    """Nominal -> float. Menerima angka, atau teks 'Rp520.000' / '520.000,00'."""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text or text == "-":
        return None
    text = re.sub(r"(?i)rp\.?\s*", "", text).replace(" ", "")
    if "," in text:  # format Indonesia: 1.100.000,00
        text = text.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+", text):  # 520.000 = lima ratus ribu
        text = text.replace(".", "")
    try:
        return float(text)
    except ValueError:
        return None


def parse_tanggal(value):
    """Tanggal -> Timestamp, atau None. Terima DD-MM-YYYY, DD/MM/YYYY,
    YYYY-MM-DD, dan tanggal Excel (datetime)."""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return None
    if isinstance(value, (datetime, pd.Timestamp)):
        return pd.Timestamp(value).normalize()
    text = str(value).strip()
    if not text or text == "-":
        return None
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%y", "%d/%m/%y"):
        try:
            return pd.Timestamp(datetime.strptime(text, fmt))
        except ValueError:
            continue
    parsed = pd.to_datetime(text, errors="coerce", dayfirst=True)
    return None if pd.isna(parsed) else parsed.normalize()


def parse_bulan(value):
    """Bulan tagihan -> Timestamp tanggal 1 bulan tsb, atau None.

    Format utama laporan: teks 'MM-YYYY' (misal '11-2026'). Juga terima
    'YYYY-MM', 'MM/YYYY', dan tanggal Excel.
    """
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return None
    if isinstance(value, (datetime, pd.Timestamp)):
        ts = pd.Timestamp(value)
        return pd.Timestamp(ts.year, ts.month, 1)
    text = str(value).strip()
    m = re.fullmatch(r"(\d{1,2})[-/](\d{4})", text)
    if m:
        month, year = int(m.group(1)), int(m.group(2))
    else:
        m = re.fullmatch(r"(\d{4})[-/](\d{1,2})", text)
        if not m:
            return None
        year, month = int(m.group(1)), int(m.group(2))
    if not 1 <= month <= 12:
        return None
    return pd.Timestamp(year, month, 1)


def _is_placeholder(value) -> bool:
    return isinstance(value, str) and value.strip() in ("-", "")


def parse_laporan_pembayaran(uploaded):
    """Baca file laporan pembayaran -> (data, meta).

    data : DataFrame transaksi saja (ringkasan & kolom catatan dibuang,
           baris lanjutan sudah dilengkapi kolom header transaksinya).
    meta : dict info laporan dari baris di atas header
           (misal {'Sekolah': 'SDIT Qu At-Tartil', 'Tanggal': '01-11-2026 ...'}).

    Mengangkat ValueError dengan pesan siap tampil kalau formatnya tidak
    dikenali.
    """
    try:
        raw_df = pd.read_excel(uploaded, header=None, dtype=object)
    except Exception as e:
        raise ValueError(f"Gagal membaca file: {e}") from e

    header_row_idx = None
    for i, row in raw_df.iterrows():
        vals = [normalize(v) for v in row.tolist() if pd.notna(v)]
        if "NO REF" in vals and "SISWA" in vals:
            header_row_idx = i
            break
    if header_row_idx is None:
        raise ValueError(
            "Tidak menemukan baris header (kolom 'No Ref' & 'Siswa') di file ini. "
            "Pastikan formatnya sama seperti laporan pembayaran ISMA "
            "(contoh format baru: SDIT.xlsx)."
        )

    # Info laporan di atas header: pasangan 'Label :' | nilai.
    meta = {}
    for _, row in raw_df.iloc[:header_row_idx].iterrows():
        cells = [c for c in row.tolist() if pd.notna(c) and str(c).strip()]
        if len(cells) >= 2:
            label = str(cells[0]).strip().rstrip(":").strip()
            meta[label] = str(cells[1]).strip()

    # Hanya kolom berheader yang dipakai; header duplikat diambil yang pertama.
    headers = raw_df.iloc[header_row_idx].tolist()
    keep_idx, seen = [], set()
    for idx, h in enumerate(headers):
        if pd.isna(h) or not str(h).strip():
            continue
        name = str(h).strip()
        if normalize(name) in seen:
            continue
        seen.add(normalize(name))
        keep_idx.append(idx)

    data = raw_df.iloc[header_row_idx + 1:, keep_idx].copy()
    data.columns = [str(headers[i]).strip() for i in keep_idx]
    data = data.reset_index(drop=True)

    # Buang blok ringkasan di bawah data (Jenis Tagihan / Akun Bank /
    # Subtotal ... / Total Pembayaran) beserta semua baris sesudahnya.
    col_no = find_column(data, ["No"])
    if col_no is not None:
        cut = len(data)
        for pos, value in enumerate(data[col_no].tolist()):
            label = normalize(value) if pd.notna(value) else ""
            if label in SUMMARY_LABELS or label.startswith("SUBTOTAL"):
                cut = pos
                break
        data = data.iloc[:cut].copy()

    data = data.dropna(how="all").reset_index(drop=True)
    if data.empty:
        raise ValueError("Tidak ada baris transaksi di file ini.")

    # Placeholder "-" -> kosong (supaya tidak dianggap nama bank/tanggal).
    for name in ("Akun Bank", "Tgl Transfer"):
        col = find_column(data, [name])
        if col is not None:
            data[col] = data[col].apply(lambda v: None if _is_placeholder(v) else v)

    # Normalisasi tanggal & bulan ke format teks laporan.
    for name in ("Tgl", "Tgl Transfer"):
        col = find_column(data, [name])
        if col is not None:
            data[col] = data[col].apply(
                lambda v: (parse_tanggal(v).strftime("%d-%m-%Y")
                           if parse_tanggal(v) is not None else None)
            )
    col_bulan = find_column(data, ["Bulan"])
    if col_bulan is not None:
        data[col_bulan] = data[col_bulan].apply(
            lambda v: (parse_bulan(v).strftime("%m-%Y")
                       if parse_bulan(v) is not None else None)
        )

    for name in ("NIS", "No Ref"):
        col = find_column(data, [name])
        if col is not None:
            data[col] = data[col].apply(lambda v: clean_id(v) or None)

    for name in ("Periode", "Metode", "Siswa", "Akun Bank"):
        col = find_column(data, [name])
        if col is not None:
            data[col] = data[col].apply(
                lambda v: str(v).strip() if pd.notna(v) and str(v).strip() else None
            )

    for prod in PRODUCT_COLUMNS:
        col = find_column(data, [prod])
        if col is not None:
            data[col] = data[col].apply(parse_nominal)
    col_total = find_column(data, ["Total"])
    if col_total is not None:
        data[col_total] = data[col_total].apply(parse_nominal)

    # Ringkasan untuk ditampilkan/dicek di menu (bukan dari blok ringkasan
    # file, tapi dihitung sendiri dari baris transaksi).
    if col_no is not None:
        meta["_jumlah_transaksi"] = int(data[col_no].notna().sum())
    if col_total is not None:
        meta["_total_pembayaran"] = float(
            pd.to_numeric(data[col_total], errors="coerce").sum()
        )
    meta["_total_produk"] = float(sum(
        pd.to_numeric(data[find_column(data, [prod])], errors="coerce").sum()
        for prod in PRODUCT_COLUMNS
        if find_column(data, [prod]) is not None
    ))

    # Forward-fill kolom header transaksi hanya di dalam grup transaksi
    # yang sama (grup baru mulai di baris yang kolom No-nya terisi),
    # supaya nilai transaksi sebelumnya tidak bocor ke transaksi berikutnya
    # (misal nama bank transfer sebelumnya masuk ke transaksi cash).
    if col_no is not None:
        group = data[col_no].notna().cumsum()
        for name in HEADER_FIELDS:
            col = find_column(data, [name])
            if col is not None:
                data[col] = data.groupby(group)[col].ffill()

    return data, meta
