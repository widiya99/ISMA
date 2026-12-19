"""Master barang LTQ yang diseragamkan dengan daftar barang & jasa Accurate.

Sumber: file daftar_barang_dan_jasa_Pustaka_EKRAF_dan_USTADZ.xlsx
(Yayasan Pendidikan Islam At-Tartil, per 19 Des 2026) dari Nenden.
"""

import re


def normalize(s: str) -> str:
    s = str(s).upper()
    s = re.sub(r"[^A-Z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


# ---------------------------------------------------------------------------
# Master barang LTQ: diseragamkan dengan daftar barang & jasa Accurate
# "Pustaka EKRAF dan USTADZ" per 19 Des 2026 yang diberikan Nenden
# (50 barang: 29 Pustaka Ekraf + 21 Pustaka Ustadz), ditambah
# RISALAH MODEL BARU atas permintaan Nenden 19 Des 2026 (belum ada di
# daftar itu). Nama Barang, Kode
# Barang, Nama Satuan, dan harga jual default di bawah ini persis seperti
# di daftar itu; jumlah stok (Kts) sengaja TIDAK ikut disimpan.
# Inilah satu-satunya sumber nama/kode/satuan untuk menu LTQ: pilihan
# mapping, ITEM:ITEM NO, ITEM:NAME, dan ITEM:UNIT semuanya dari sini.
# ---------------------------------------------------------------------------
MASTER_BARANG_LTQ = [
    ('Pustaka Ustadz', 'MUTABAAH DEWASA', 'MUTABAAH DEWASA', 'pcs', 8000),
    ('Pustaka Ustadz', 'RISALAH', 'RISALAH', 'pcs', 38000),
    # Ditambahkan 19 Des 2026: muncul di laporan LTQ (Rp42.000/pcs)
    # tetapi belum ada di daftar master Accurate yang dikirim.
    # Harga di template tetap mengikuti laporan yang di-upload
    # (Subtotal/Qty), bukan harga default ini.
    ('Pustaka Ustadz', 'RISALAH MODEL BARU', 'RISALAH MODEL BARU', 'pcs', 42000),
    ('Pustaka Ustadz', 'JUZ AMMA (28-30)', 'JUZ AMMA (28-30)', 'pcs', 26000),
    ('Pustaka Ekraf', '100094', 'Buku Ayat Ghorib', 'PCS', 18000),
    ('Pustaka Ustadz', 'RAPOT DEWASA', 'RAPOT DEWASA', 'pcs', 8000),
    ('Pustaka Ustadz', 'Juz amma 30', 'Juz amma 30', 'pcs', 0),
    ('Pustaka Ustadz', 'Hutang Konsinyasi', 'Hutang Konsinyasi', '', 0),
    ('Pustaka Ustadz', 'MUSHAF BESAR SLETING BARU', 'MUSHAF BESAR SLETING BARU', 'pcs', 0),
    ('Pustaka Ustadz', 'MUSHAF HAFALAN KECIL', 'MUSHAF HAFALAN KECIL', 'pcs', 85000),
    ('Pustaka Ustadz', 'Buku Ilmu Tajwid DR. Aiman', 'Buku Ilmu Tajwid DR. Aiman', 'pcs', 35000),
    ('Pustaka Ustadz', 'IQRO DEWASA KERTAS BURAM', 'IQRO DEWASA KERTAS BURAM', 'pcs', 18000),
    ('Pustaka Ustadz', 'IQRO DEWASA (HVS PUTIH WARNA)', 'IQRO DEWASA (HVS PUTIH WARNA)', 'pcs', 27000),
    ('Pustaka Ustadz', 'IQRO KLASIK', 'IQRO KLASIK', 'pcs', 200000),
    ('Pustaka Ustadz', 'IQRO SATUAN', 'IQRO SATUAN', 'pcs', 10000),
    ('Pustaka Ustadz', 'JUZ AMMA (26-30)', 'JUZ AMMA (26-30)', 'pcs', 34000),
    ('Pustaka Ekraf', 'AL-MATSUROT SUGHRO', 'AL-MATSUROT SUGHRO', 'pcs', 3000),
    ('Pustaka Ekraf', 'BACALAH', 'BACALAH', 'pcs', 10000),
    ('Pustaka Ustadz', 'MUSHAF SLETING KECIL', 'MUSHAF SLETING KECIL', 'pcs', 84000),
    ('Pustaka Ekraf', 'BUKTI PENERIMAAN KAS KECIL', 'BUKTI PENERIMAAN KAS KECIL', 'pcs', 20000),
    ('Pustaka Ekraf', 'SAMPUL RAPOT TK1', 'SAMPUL RAPOT TK1', 'pcs', 50000),
    ('Pustaka Ustadz', 'MUSHAF ATTARTIL B5', 'MUSHAF ATTARTIL B5', 'pcs', 95000),
    ('Pustaka Ekraf', 'BUKTI PENGELUARAN KAS', 'BUKTI PENGELUARAN KAS', 'pcs', 20000),
    ('Pustaka Ekraf', 'SAMPUL RAPOT TK2', 'SAMPUL RAPOT TK2', 'pcs', 50000),
    ('Pustaka Ekraf', 'BUKU ABU HAWARIY', 'BUKU ABU HAWARIY', 'pcs', 85000),
    ('Pustaka Ustadz', 'JUZ AMMA (1-2)', 'JUZ AMMA (1-2)', 'pcs', 24000),
    ('Pustaka Ekraf', 'BUKU BAHASA ARAB', 'BUKU BAHASA ARAB', 'pcs', 70000),
    ('Pustaka Ekraf', '100101', 'Kartu Infak', 'PCS', 0),
    ('Pustaka Ustadz', 'IQRA ANAK 6 JILID', 'IQRA ANAK 6 JILID', 'pcs', 46000),
    ('Pustaka Ekraf', 'BUKU DIROSAH TKIT', 'BUKU DIROSAH TKIT', 'pcs', 15000),
    ('Pustaka Ekraf', 'BUKU KETIKA PENGHAFAL JATUH CINTA', 'BUKU KETIKA PENGHAFAL JATUH CINTA', 'pcs', 65000),
    ('Pustaka Ustadz', 'RAPOT ANAK', 'RAPOT ANAK', 'pcs', 8000),
    ('Pustaka Ekraf', 'BUKU MENULIS JUZ 30', 'BUKU MENULIS JUZ 30', 'pcs', 20000),
    ('Pustaka Ustadz', 'MUTABAAH ANAK', 'MUTABAAH ANAK', 'pcs', 8000),
    ('Pustaka Ustadz', 'METODE KUNCI', 'METODE KUNCI', 'pcs', 8000),
    ('Pustaka Ekraf', 'BUKU PINTAR MEMBACA', 'BUKU PINTAR MEMBACA', 'pcs', 35000),
    ('Pustaka Ekraf', '100174', 'Buku Prestasi Iqra SDIT', 'PCS', 0),
    ('Pustaka Ekraf', 'BUKU PINTAR TAUD', 'Buku Pintar Prestasi Taud', 'pcs', 20000),
    ('Pustaka Ekraf', '100172', 'Buku Kelompok A ( Hijaiyah, Angka, Abjad, Garis)', 'PCS', 0),
    ('Pustaka Ekraf', '100173', 'Buku Kelompok B ( Hijaiyah, Abjad )', 'PCS', 0),
    ('Pustaka Ekraf', '100171', 'Buku Paket', 'PCS', 0),
    # BUKU MENULIS HIJAIYYAH (kode 100256 di daftar master) berstatus
    # Non Aktif di Accurate (error import 19 Des 2026), jadi atas
    # pilihan Nenden dipetakan ke barang aktif BUKU HIJAIYAH ini.
    ('Pustaka Ekraf', '100045', 'BUKU HIJAIYAH', 'PCS', 12000),
    ('Pustaka Ekraf', '100176', 'Buku Prestasi', 'PCS', 0),
    ('Pustaka Ekraf', 'CEPAT MEMBACA', 'CEPAT MEMBACA', 'pcs', 10000),
    ('Pustaka Ekraf', 'HADITS DOA SD BAGIAN 2', 'HADITS DOA SD BAGIAN 2', 'pcs', 10000),
    ('Pustaka Ekraf', 'MEJA LEKAR', 'MEJA LEKAR', 'bh', 50000),
    ('Pustaka Ekraf', '100175', 'Buku Panduan Doa dan Hadis', 'PCS', 12000),
    ('Pustaka Ekraf', 'MUTABAAH KC', 'MUTABAAH KC', 'pcs', 15000),
    ('Pustaka Ekraf', 'MUTABAAH TAUD', 'MUTABAAH TAUD', 'pcs', 20000),
    ('Pustaka Ekraf', 'TAS AT TARTIL', 'TAS AT TARTIL', 'pcs', 6000),
    ('Pustaka Ekraf', 'Buku Mutabaah AGQ', 'Buku Mutabaah AGQ', 'pcs', 0),
]

# Nama lama di tabel konversi cabang / aplikasi yang sekarang nama
# resminya di master berbeda. Alias hanya dipakai untuk mengenali nama
# lama; yang ditulis ke template selalu nama resmi master.
ALIAS_NAMA_ACCURATE = {
    "Buku Pintar": "Buku Prestasi Iqra SDIT",          # kode 100174
    "BUKU PINTAR TAUD": "Buku Pintar Prestasi Taud",   # kode BUKU PINTAR TAUD
    "BUKU MENULIS HIJAIYYAH": "BUKU HIJAIYAH",         # 100256 non-aktif -> kode 100045
    "BUKU MENULIS HIJAIYAH": "BUKU HIJAIYAH",
    "Almatsurat Sughro": "AL-MATSUROT SUGHRO",
}

MASTER_BY_NAME = {normalize(nama): (kategori, kode, nama, satuan, harga)
                  for kategori, kode, nama, satuan, harga in MASTER_BARANG_LTQ}
MASTER_BY_CODE = {normalize(kode): (kategori, kode, nama, satuan, harga)
                  for kategori, kode, nama, satuan, harga in MASTER_BARANG_LTQ}
ALIAS_BY_NORMALIZED = {normalize(k): v for k, v in ALIAS_NAMA_ACCURATE.items()}

# Mapping Nama Produk Accurate -> Kode Barang, dari master (+ alias lama).
PRODUCT_CODE_TABLE = [(nama, kode) for _, kode, nama, _, _ in MASTER_BARANG_LTQ]
PRODUCT_CODE_MAP = {normalize(nama): kode for nama, kode in PRODUCT_CODE_TABLE}
for _alias, _resmi in ALIAS_NAMA_ACCURATE.items():
    PRODUCT_CODE_MAP[normalize(_alias)] = MASTER_BY_NAME[normalize(_resmi)][1]

# Mapping Kode/Nama Produk Accurate -> Satuan, persis Nama Satuan master
# (termasuk beda huruf besar/kecil "PCS" vs "pcs" dan "bh" untuk MEJA LEKAR).
UNIT_TABLE = [(kode, satuan) for _, kode, _, satuan, _ in MASTER_BARANG_LTQ if satuan]
UNIT_MAP = {}
for _kategori, _kode, _nama, _satuan, _harga in MASTER_BARANG_LTQ:
    if _satuan:
        UNIT_MAP[normalize(_kode)] = _satuan
        UNIT_MAP[normalize(_nama)] = _satuan
for _alias, _resmi in ALIAS_NAMA_ACCURATE.items():
    _satuan = MASTER_BY_NAME[normalize(_resmi)][3]
    if _satuan:
        UNIT_MAP[normalize(_alias)] = _satuan
DEFAULT_UNIT = "pcs"


def canonical_accurate_name(name):
    """Nama resmi master untuk sebuah nama Accurate (atau alias lamanya).

    Mengembalikan None bila nama itu tidak ada di master daftar barang
    Pustaka EKRAF/USTADZ, supaya item tersebut tidak diam-diam masuk
    template dengan nama/kode yang tidak dikenal Accurate.
    """
    if not name:
        return None
    key = normalize(name)
    if key in MASTER_BY_NAME:
        return MASTER_BY_NAME[key][2]
    resmi = ALIAS_BY_NORMALIZED.get(key)
    if resmi and normalize(resmi) in MASTER_BY_NAME:
        return MASTER_BY_NAME[normalize(resmi)][2]
    return None


def master_item(accurate_name):
    """Baris master (kategori, kode, nama, satuan, harga) atau None."""
    resmi = canonical_accurate_name(accurate_name)
    return MASTER_BY_NAME[normalize(resmi)] if resmi else None


def get_unit(accurate_name: str, kode_produk: str) -> str:
    """ITEM:UNIT persis Nama Satuan di master, dicari via kode lalu nama."""
    if kode_produk:
        u = UNIT_MAP.get(normalize(kode_produk))
        if u:
            return u
    if accurate_name:
        u = UNIT_MAP.get(normalize(accurate_name))
        if u:
            return u
    return DEFAULT_UNIT


def guess_accurate_name(item, accurate_from_table):
    """Tebakan nama resmi master untuk satu nama item laporan.

    Urutan: padanan tabel konversi cabang (diseragamkan ke nama master),
    lalu nama item itu sendiri bila persis ada di master. Mengembalikan
    (nama_resmi_atau_None, sumber) dengan sumber "tabel", "master", None.
    """
    dari_tabel = canonical_accurate_name(accurate_from_table)
    if dari_tabel:
        return dari_tabel, "tabel"
    langsung = canonical_accurate_name(item)
    if langsung:
        return langsung, "master"
    return None, None
