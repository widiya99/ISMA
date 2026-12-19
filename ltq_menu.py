import io
import re
from datetime import datetime

import pandas as pd
import streamlit as st

from laporan_ltq import parse_laporan_ltq_pdf




st.markdown("""
<style>
[data-testid="stAppDeployButton"], .stAppToolbar {display: none;}
</style>
""", unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# Master data (hardcoded sesuai spesifikasi)
# ---------------------------------------------------------------------------

CUSTOMERS = [
    {"id": "C.00002", "nama": "Buku Pustaka di LTQ Cibatu", "area": "Cibatu"},
    {"id": "C.00004", "nama": "Buku Pustaka di LTQ Cikembar", "area": "Cikembar"},
    {"id": "C.00003", "nama": "Buku Pustaka di LTQ Citamiang", "area": "Citamiang"},
    {"id": "C.00001", "nama": "Buku Pustaka di LTQ Karamat", "area": "Karamat"},
    {"id": "C.00005", "nama": "Buku Pustaka di LTQ Karang Tengah", "area": "Karang Tengah"},
]

WAREHOUSE_MAP = {
    "Cibatu": "Gudang Pustaka LTQ Cibatu",
    "Cikembar": "Gudang Pustaka LTQ Cikembar",
    "Citamiang": "Gudang Pustaka LTQ Citamiang",
    "Karamat": "Gudang Pustaka LTQ Karamat",
    "Karang Tengah": "Gudang Pustaka LTQ Karang Tengah",
}

# ---------------------------------------------------------------------------
# Tabel konversi Nama Produk SIPP -> Nama Produk Accurate, PER CABANG LTQ
# Sumber: daftar_konversi_nama_produk_pustaka_di_LTQ.xlsx (ditanam langsung
# di kode supaya mapping jelas & konsisten, tidak perlu upload ulang tiap kali)
# Nilai None artinya kolom "Nama Produk di Accurate" memang kosong di tabel
# sumber -> item ini otomatis dianggap belum punya padanan di Accurate.
# ---------------------------------------------------------------------------
CONVERSION_TABLES = {
    "Karamat": [
        ("AYAT GHORIBAH", "Buku Ayat Ghorib"),
        ("AL-MATSUROT SUGHRO", "AL-MATSUROT SUGHRO"),
        ("Buku At Tartil", None),
        ("BUKU BAHASA ARAB - 2025", "BUKU BAHASA ARAB"),
        ("BUKU MENULIS HIJAIYAH", "AL-MATSUROT SUGHRO"),
        ("IQRO DEWASA (HVS PUTIH WARNA)", "IQRO DEWASA (HVS PUTIH WARNA)"),
        ("Juz amma 30", "Juz amma 30"),
        ("MUSHAF BESAR SLETING BARU", "MUSHAF BESAR SLETING BARU"),
        ("BUKU MENULIS JUZ 30", "BUKU MENULIS JUZ 30"),
        ("FASILITAS KELAS ANDALUSIA", None),
        ("FASILITAS KELAS MEKAH", None),
        ("FASILITAS KELAS MADINAH", None),
        ("FASILITAS KELAS PALESTINA", None),
        ("FASILITAS KELAS PEMULA", None),
        ("FASILITAS KELAS TALAQQI", None),
        ("FASILITAS KELAS TAHSIN TEORI", None),
        ("IQRA ANAK 6 JILID", "IQRA ANAK 6 JILID"),
        ("IQRA ANAK SATUAN", "IQRO SATUAN"),
        ("IQRA DEWASA", "IQRO DEWASA (HVS PUTIH WARNA)"),
        ("IQRA DEWASA 2025", None),
        ("IQRO DEWASA KERTAS BURAM", "IQRO DEWASA KERTAS BURAM"),
        ("IQRA KLASIKAL", "IQRO KLASIK"),
        ("JUZ AMMA 28-30", "JUZ AMMA (28-30)"),
        ("JUZ AMMA 1 - 2", "JUZ AMMA (1-2)"),
        ("JUZ AMMA 26-30", "JUZ AMMA (26-30)"),
        ("KARTU INFAK", "Kartu Infak"),
        ("LEKKER KECIL", "MEJA LEKAR"),
        ("MUTABAAH ANAK", "MUTABAAH ANAK"),
        ("MUSHAF AT TARTIL B5", "MUSHAF ATTARTIL B5"),
        ("MATB5/Wakaf", None),
        ("MUTABAAH DEWASA", "MUTABAAH DEWASA"),
        ("MUSHAF HAFALAH KECIL", "MUSHAF HAFALAN KECIL"),
        ("METODE KUNCI", "METODE KUNCI"),
        ("MUSHAF SLETING KECIL", "MUSHAF SLETING KECIL"),
        ("RAPOT ANAK", "RAPOT ANAK"),
        ("RAPOT DEWASA", "RAPOT DEWASA"),
        ("RISALAH", "RISALAH"),
        ("TAS AT TARTIL", "TAS AT TARTIL"),
        ("BUKU MENULIS HIJAIYYAH", "BUKU MENULIS HIJAIYYAH"),
        ("Buku Ayat Ghorib", "Buku Ayat Ghorib"),
    ],
    "Cibatu": [
        ("AYAT GHORIBAH", "BUKU AYAT GHORIB"),
        ("AL-MATSUROT SUGHRO", "AL-MATSUROT SUGHRO"),
        ("BUKU BAHASA ARAB 2", "BUKU BAHASA ARAB"),
        ("MUSHAF SLETING KECIL", "MUSHAF SLETING KECIL"),
        ("Buku Tulis", None),
        ("BUKU MENULIS HIJAIYAH", "AL-MATSUROT SUGHRO"),
        ("BUKU MENULIS JUZ 30", "BUKU MENULIS JUZ 30"),
        ("FASILITAS KELAS ANDALUSIA", None),
        ("FASILITAS KELAS MEKAH", None),
        ("FASILITAS KELAS MADINAH", None),
        ("FASILITAS KELAS PALESTINA", None),
        ("FASILITAS KELAS PEMULA", None),
        ("FASILITAS KELAS TALAQQI", None),
        ("FASILITAS KELAS TAHSIN TEORI", None),
        ("IQRA ANAK 6 JILID", "IQRA ANAK 6 JILID"),
        ("IQRA DEWASA", "IQRO DEWASA (HVS PUTIH WARNA)"),
        ("IQRA DEWASA 2", None),
        ("IQRA KLASIKAL", "IQRO KLASIK"),
        ("Iqro Klasikal", None),
        ("IQRA ANAK SATUAN", "IQRO SATUAN"),
        ("JUZ AMMA 28-30", "JUZ AMMA (28-30)"),
        ("JUZ AMMA 26-30", "JUZ AMMA (26-30)"),
        ("KARTU INFAK", "Kartu Infak"),
        ("MUTABAAH ANAK", "MUTABAAH ANAK"),
        ("MUSHAF AT TARTIL B5", "MUSHAF ATTARTIL B5"),
        ("MUTABAAH DEWASA", "MUTABAAH DEWASA"),
        ("MUSHAF HAFALAN KECIL (tosca)", "MUSHAF HAFALAN KECIL"),
        ("METODE KUNCI", "METODE KUNCI"),
        ("MUSHAF SLETING", "MUSHAF BESAR SLETING BARU"),
        ("Mushaf Waqaf & ibtida", None),
        ("Mushaf Hafalan Besar", "MUSHAF ATTARTIL B5"),
        ("Mushaf Hafalan Kecil", "MUSHAF HAFALAN KECIL"),
        ("RAPOT ANAK", "RAPOT ANAK"),
        ("RAPOT DEWASA", "RAPOT DEWASA"),
        ("RISALAH", "RISALAH"),
        ("Buku Risalah", "RISALAH"),
        ("Risalah", "RISALAH"),
        ("TAS AT-TARTIL", "TAS AT TARTIL"),
        ("JUZ 30", "JUZ AMMA 30"),
        ("BUKU MENULIS HIJAIYYAH", "BUKU MENULIS HIJAIYYAH"),
        ("Juz amma 30", "Juz amma 30"),
        ("Buku Ayat Ghorib", "Buku Ayat Ghorib"),
    ],
    "Citamiang": [
        ("AYAT GHORIBAH", "BUKU AYAT GHORIB"),
        ("Ayat Ghorib Baru", "BUKU AYAT GHORIB"),
        ("Al Matsurot", "AL-MATSUROT SUGHRO"),
        ("AL-MATSURAT SUGHRO", "AL-MATSUROT SUGHRO"),
        ("BUKU BAHASA ARAB 2", "BUKU BAHASA ARAB"),
        ("Buku Ayat Ghorib", "Buku Ayat Ghorib"),
        ("Buku Bahasa Arab BAru", "BUKU BAHASA ARAB"),
        ("Buku Attibyan", None),
        ("Buku Gambar", None),
        ("Buku Menulis Hijaiyah", "BUKU MENULIS HIJAIYYAH"),
        ("Buku Rumah Tahfidz", None),
        ("Buku Tulis", None),
        ("BUKU MENULIS JUZ 30", "BUKU MENULIS JUZ 30"),
        ("BUKU MENULIS HIJAIYAH", "BUKU MENULIS HIJAIYYAH"),
        ("CD Murottal", None),
        ("FASILITAS KELAS ANDALUSIA", None),
        ("FASILITAS KELAS MEKAH", None),
        ("FASILITAS KELAS MADINAH", None),
        ("FASILITAS KELAS PALESTINA", None),
        ("FASILITAS KELAS PEMULA", None),
        ("FASILITAS KELAS TALAQQI", None),
        ("FASILITAS KELAS TAHSIN TEORI", None),
        ("Hadits Arbain", None),
        ("IQRO ANAK 6 JILID", "IQRA ANAK 6 JILID"),
        ("IQRO DEWASA", "IQRO DEWASA (HVS PUTIH WARNA)"),
        ("IQRO DEWASA BURAM", "IQRO DEWASA KERTAS BURAM"),
        ("IQRO KLASIKAL", "IQRO KLASIK"),
        ("Iqro Anak", "IQRA ANAK 6 JILID"),
        ("Iqro Dewasa", "IQRO DEWASA (HVS PUTIH WARNA)"),
        ("Iqro Satuan", "IQRO SATUAN"),
        ("Iqro Klasikal", "IQRO KLASIK"),
        ("IQRO SATUAN", "IQRO SATUAN"),
        ("JUZ AMMA 30", "Juz Amma 30"),
        ("JUZ-AMMA (28-30)", "JUZ AMMA (28-30)"),
        ("Juz 28 - 30", "JUZ AMMA (28-30)"),
        ("JUZ-AMMA(26-30)", "JUZ AMMA (26-30)"),
        ("KARTU INFAK", "Kartu Infak"),
        ("Kaos Kaki", None),
        ("Kaos Kaki Baru", None),
        ("Kartu SPP Baru", "Kartu Infak"),
        ("LEKKER KECIL", "MEJA LEKAR"),
        ("MUTABAAH ANAK", "MUTABAAH ANAK"),
        ("MUSHAF AT TARTIL B5", "MUSHAF ATTARTIL B5"),
        ("Mushaf At Tartil B5", "MUSHAF ATTARTIL B5"),
        ("MUTABAAH DEWASA", "MUTABAAH DEWASA"),
        ("MUSHAF HAFALAN KECIL", "MUSHAF HAFALAN KECIL"),
        ("METODE KUNCI", "METODE KUNCI"),
        ("Metode Kunci", "METODE KUNCI"),
        ("Manset", None),
        ("Manset Panjang", None),
        ("MUSHAF SLETING", "MUSHAF BESAR SLETING BARU"),
        ("Mushaf Besar", "MUSHAF ATTARTIL B5"),
        ("Mushaf Kecil", "MUSHAF HAFALAN KECIL"),
        ("Mushaf Sleting", "MUSHAF HAFALAN KECIL"),
        ("Mushaf sleting Besar", "MUSHAF BESAR SLETING BARU"),
        ("Mushaf Waqaf & ibtida", None),
        ("Mushaf Hafalan Besar", "MUSHAF ATTARTIL B5"),
        ("Mushaf Hafalan Kecil", "MUSHAF HAFALAN KECIL"),
        ("MUSHAF SLETING BESAR", "MUSHAF BESAR SLETING BARU"),
        ("Mutabaah Dewasa", "MUTABAAH DEWASA"),
        ("Mutabaah Anak", "MUTABAAH ANAK"),
        ("Penghapus", None),
        ("Pin Besar", None),
        ("Pin Kecil", None),
        ("RAPOT ANAK", "RAPOT ANAK"),
        ("RAPOT DEWASA", "RAPOT DEWASA"),
        ("RISALAH 3", "RISALAH"),
        ("Raport Dewasa", "RAPOT DEWASA"),
        ("Raport Anak", "RAPOT ANAK"),
        ("RISALAH", "RISALAH"),
        ("Buku Risalah", "RISALAH"),
        ("Risalah", "RISALAH"),
        ("TAS AT-TARTIL", "TAS AT TARTIL"),
        ("Tas At-Tartil", "TAS AT TARTIL"),
        ("IQRA ANAK 6 JILID", "IQRA ANAK 6 JILID"),
        ("(Item Tidak Diketahui - ID IQRO DEWASA KERTAS B)", "IQRO DEWASA KERTAS BURAM"),
        ("IQRO DEWASA KERTAS BURAM", "IQRO DEWASA KERTAS BURAM"),
        ("BUKU MENULIS HIJAIYYAH", "BUKU MENULIS HIJAIYYAH"),
    ],
    "Cikembar": [
        ("AYAT GHORIBAH", "BUKU AYAT GHORIB"),
        ("AL-MATSUROT SUGHRO", "AL-MATSUROT SUGHRO"),
        ("BUKU MENULIS HIJAIYAH", "BUKU MENULIS HIJAIYYAH"),
        ("BUKU MENULIS JUZ 30", "BUKU MENULIS JUZ 30"),
        ("FASILITAS KELAS ANDALUSIA", None),
        ("FASILITAS KELAS MEKAH", None),
        ("FASILITAS KELAS MADINAH", None),
        ("FASILITAS KELAS PALESTINA", None),
        ("FASILITAS KELAS PEMULA", None),
        ("FASILITAS KELAS TALAQQI", None),
        ("FASILITAS KELAS TAHSIN TEORI", None),
        ("IQRA ANAK 6 JILID", "IQRA ANAK 6 JILID"),
        ("IQRA ANAK SATUAN", "IQRO SATUAN"),
        ("IQRA DEWASA", "IQRO DEWASA (HVS PUTIH WARNA)"),
        ("IQRA KLASIKAL", "IQRO KLASIK"),
        ("IQRA DEWASA KERTAS BURAM", "IQRO DEWASA KERTAS BURAM"),
        ("JUZ AMMA 28-30", "JUZ AMMA (28-30)"),
        ("JUZ AMMA 26 - 30", "JUZ AMMA (26-30)"),
        ("KARTU INFAK", "Kartu Infak"),
        ("LEKKER KECIL", "MEJA LEKAR"),
        ("MUTABAAH ANAK", "MUTABAAH ANAK"),
        ("MUSHAF AT TARTIL B5", "MUSHAF ATTARTIL B5"),
        ("MUTABAAH DEWASA", "MUTABAAH DEWASA"),
        ("MUSHAF HAFALAH KECIL", "MUSHAF HAFALAN KECIL"),
        ("METODE KUNCI", "METODE KUNCI"),
        ("MUSHAF SLETING KECIL", "MUSHAF SLETING KECIL"),
        ("RAPOT ANAK", "RAPOT ANAK"),
        ("RAPOT DEWASA", "RAPOT DEWASA"),
        ("RISALAH", "RISALAH"),
        ("TAS AT TARTIL", "TAS AT TARTIL"),
        ("JUZ AMMA 30", "JUZ AMMA 30"),
        ("(Item Tidak Diketahui - ID IQRO DEWASA KERTAS B)", "IQRO DEWASA KERTAS BURAM"),
        ("IQRO DEWASA KERTAS BURAM", "IQRO DEWASA KERTAS BURAM"),
    ],
    "Karang Tengah": [
        ("AYAT GHORIBAH", "BUKU AYAT GHORIB"),
        ("Al Matsurot", "AL-MATSUROT SUGHRO"),
        ("AL-MATSURAT SUGHRO", "AL-MATSUROT SUGHRO"),
        ("Buku Ilmu Tajwid Bergambar", "Buku Ilmu Tajwid DR. Aiman"),
        ("BUKU BAHASA ARAB 1", "BUKU BAHASA ARAB"),
        ("BUKU BAHASA ARAB 2", "BUKU BAHASA ARAB"),
        ("Buku Bahasa Arab BAru", "BUKU BAHASA ARAB"),
        ("Buku Attibyan", None),
        ("Buku Gambar", "BUKU ABU HAWARIY"),
        ("IQRA ANAK 6 JILID", "IQRA ANAK 6 JILID"),
        ("(Item Tidak Diketahui - ID IQRO DEWASA KERTAS B)", "IQRO DEWASA KERTAS BURAM"),
        ("BUKU MENULIS HIJAIYYAH", "Buku Hijaiyah"),
        ("Buku Rumah Tahfidz", None),
        ("Buku Tulis", None),
        ("Buku Tabungan", "Kartu Infak"),
        ("BUKU MENULIS JUZ 30", "BUKU MENULIS JUZ 30"),
        ("BUKU MENULIS HIJAIYAH", "BUKU MENULIS HIJAIYYAH"),
        ("BUKU MEWARNAI", None),
        ("CD Murottal", None),
        ("FASILITAS KELAS ANDALUSIA", None),
        ("FASILITAS KELAS MEKAH", None),
        ("FASILITAS KELAS MADINAH", None),
        ("FASILITAS KELAS PALESTINA", None),
        ("FASILITAS KELAS PEMULA", None),
        ("FASILITAS KELAS TALAQQI", None),
        ("FASILITAS KELAS TAHSIN TEORI", None),
        ("Hadits Arbain", None),
        ("IQRO KLASIKAL", "IQRO KLASIK"),
        ("Iqro Satuan", "IQRO SATUAN"),
        ("Iqro Klasikal", "IQRO KLASIK"),
        ("Iqro Anak 6 Jilid Terbaru", "IQRA ANAK 6 JILID"),
        ("IQRO DEWASA (BURAM)", "IQRO DEWASA KERTAS BURAM"),
        ("Iqro Dewasa Baru", "IQRO DEWASA (HVS PUTIH WARNA)"),
        ("iqro paket harga lama", "IQRA ANAK 6 JILID"),
        ("IQRO SATUAN", "IQRO SATUAN"),
        ("Juz Amma 26-30", "JUZ AMMA (26-30)"),
        ("Juz Amma 28-30", "JUZ AMMA (28-30)"),
        ("KARTU INFAK", "Kartu Infak"),
        ("LEKKER KECIL", "MEJA LEKAR"),
        ("MUTABAAH ANAK", "MUTABAAH ANAK"),
        ("MUSHAF AT TARTIL B5", "MUSHAF ATTARTIL B5"),
        ("MUTABAAH DEWASA", "MUTABAAH DEWASA"),
        ("MUSHAF HAFALAN KECIL", "MUSHAF HAFALAN KECIL"),
        ("METODE KUNCI", "METODE KUNCI"),
        ("Mushaf Sleting", "MUSHAF BESAR SLETING BARU"),
        ("Mushaf Besar", "MUSHAF ATTARTIL B5"),
        ("Mushaf Kecil", "MUSHAF SLETING KECIL"),
        ("Mushaf sleting Besar", "MUSHAF BESAR SLETING BARU"),
        ("Mushaf Waqaf & ibtida", None),
        ("Mushaf Hafalan Besar", "MUSHAF ATTARTIL B5"),
        ("Mushaf Hafalan Kecil", "MUSHAF HAFALAN KECIL"),
        ("Mushaf Besar Baru", "MUSHAF BESAR SLETING BARU"),
        ("Penghapus", None),
        ("Pin Besar", None),
        ("Pin Kecil", None),
        ("RAPOT ANAK", "RAPOT ANAK"),
        ("RAPOT DEWASA", "RAPOT DEWASA"),
        ("RISALAH", "RISALAH"),
        ("Risalah", "RISALAH"),
        ("TAS AT-TARTIL", "TAS AT TARTIL"),
        ("Pustaka Ekraf", None),
        ("(Item Tidak Diketahui - ID IQRO DEWASA (HVS PUT)", "IQRO DEWASA (HVS PUTIH WARNA)"),
        ("IQRO DEWASA (HVS PUTIH WARNA)", "IQRO DEWASA (HVS PUTIH WARNA)"),
    ],
}

UNREGISTERED_LABEL = "‼️ TIDAK TERDAFTAR (perlu didaftarkan manual)"


# ---------------------------------------------------------------------------
# Header lengkap sesuai template Accurate (urutan HARUS persis seperti ini).
# ---------------------------------------------------------------------------
OUTPUT_HEADERS = [
    "CUSTOMER NO", "NUMBER", "BRANCH", "DATE", "TAXABLE", "ADDRESS",
    "TOTAL INCLUDING VAT", "TAX INVOICE NUMBER", "ADVANCE INVOICE",
    "INVOICE DISCOUNT (%)", "INVOICE DISCOUNT (Rp)", "DESCRIPTION", "PO NO",
    "SHIPPING", "SHIPPING DATE", "FOB", "PAYMENT TERMS", "DUE DATE",
    "PAYING BANK", "PAYMENT VALUE",
    "CUSTOM CHARACTER 1", "CUSTOM CHARACTER 2", "CUSTOM CHARACTER 3",
    "CUSTOM CHARACTER 4", "CUSTOM CHARACTER 5", "CUSTOM CHARACTER 6",
    "CUSTOM CHARACTER 7", "CUSTOM CHARACTER 8", "CUSTOM CHARACTER 9",
    "CUSTOM CHARACTER 10",
    "CUSTOM NUMBER 1", "CUSTOM NUMBER 2", "CUSTOM NUMBER 3",
    "CUSTOM NUMBER 4", "CUSTOM NUMBER 5", "CUSTOM NUMBER 6",
    "CUSTOM NUMBER 7", "CUSTOM NUMBER 8", "CUSTOM NUMBER 9",
    "CUSTOM NUMBER 10",
    "CUSTOM DATE 1", "CUSTOM DATE 2",
    "VA NUMBER", "ACCOUNT RECEIVABLE NUMBER", "PAYMENT WITH UNIQUE CODE",
    "SUB COMPANY CODE",
    "ITEM:ITEM NO", "ITEM:QUANTITY", "ITEM:UNITPRICE", "ITEM:UNIT",
    "ITEM:WAREHOUSE NAME ",
    "ITEM:NAME", "ITEM:ITEM DISCOUNT (%)", "ITEM:ITEM DISCOUNT (RP)",
    "ITEM:ITEM NOTES", "ITEM:SALESMAN ID", "ITEM:DEPT NAME",
    "ITEM:PROJECT NO",
    "ITEM:CUSTOM CHARACTER 1", "ITEM:CUSTOM CHARACTER 2",
    "ITEM:CUSTOM CHARACTER 3", "ITEM:CUSTOM CHARACTER 4",
    "ITEM:CUSTOM CHARACTER 5", "ITEM:CUSTOM CHARACTER 6",
    "ITEM:CUSTOM CHARACTER 7", "ITEM:CUSTOM CHARACTER 8",
    "ITEM:CUSTOM CHARACTER 9", "ITEM:CUSTOM CHARACTER 10",
    "ITEM:CUSTOM CHARACTER 11", "ITEM:CUSTOM CHARACTER 12",
    "ITEM:CUSTOM CHARACTER 13", "ITEM:CUSTOM CHARACTER 14",
    "ITEM:CUSTOM CHARACTER 15",
    "ITEM:CUSTOM NUMBER 1", "ITEM:CUSTOM NUMBER 2", "ITEM:CUSTOM NUMBER 3",
    "ITEM:CUSTOM NUMBER 4", "ITEM:CUSTOM NUMBER 5", "ITEM:CUSTOM NUMBER 6",
    "ITEM:CUSTOM NUMBER 7", "ITEM:CUSTOM NUMBER 8", "ITEM:CUSTOM NUMBER 9",
    "ITEM:CUSTOM NUMBER 10",
    "ITEM:CUSTOM DATE 1", "ITEM:CUSTOM DATE 2",
    "ITEM:CUSTOM FINANCE CATEGORY 1", "ITEM:CUSTOM FINANCE CATEGORY 2",
    "ITEM:CUSTOM FINANCE CATEGORY 3", "ITEM:CUSTOM FINANCE CATEGORY 4",
    "ITEM:CUSTOM FINANCE CATEGORY 5", "ITEM:CUSTOM FINANCE CATEGORY 6",
    "ITEM:CUSTOM FINANCE CATEGORY 7", "ITEM:CUSTOM FINANCE CATEGORY 8",
    "ITEM:CUSTOM FINANCE CATEGORY 9", "ITEM:CUSTOM FINANCE CATEGORY 10",
    "ITEM:DELIVERY ORDER NO.", "ITEM:SALES ORDER NO",
    "EXPENSE:ACCOUNT NO", "EXPENSE:EXPENSE VALUE", "EXPENSE:EXPENSE NAME",
]

UNREGISTERED_HEADERS = [
    "Tanggal", "Nama Item", "Qty", "Subtotal (Rp)", "Catatan",
]


def normalize(s: str) -> str:
    s = str(s).upper()
    s = re.sub(r"[^A-Z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()

from master_barang_ltq import (
    MASTER_BARANG_LTQ,
    PRODUCT_CODE_MAP,
    canonical_accurate_name,
    get_unit,
    guess_accurate_name,
    master_item,
)

def build_lookup(area: str) -> dict:
    """
    Bangun dict lookup dari CONVERSION_TABLES untuk 1 cabang:
    {normalize(nama_sipp): {"sipp": nama_sipp_asli, "accurate": nama_accurate_atau_None}}
    """
    pairs = CONVERSION_TABLES.get(area, [])
    lookup = {}
    for sipp, acc in pairs:
        lookup[normalize(sipp)] = {"sipp": sipp, "accurate": acc}
    return lookup


def find_column(df: pd.DataFrame, candidates: list) -> str:
    cols_norm = {normalize(c): c for c in df.columns}
    for cand in candidates:
        cand_n = normalize(cand)
        if cand_n in cols_norm:
            return cols_norm[cand_n]
    for cand in candidates:
        cand_n = normalize(cand)
        for cn, orig in cols_norm.items():
            if cand_n in cn or cn in cand_n:
                return orig
    return None


st.title("📚 Konversi Transaksi Accurate Attartil")
st.caption(
    "Upload laporan penjualan fasilitas belajar (PDF atau Excel) untuk 1 cabang LTQ, "
    "lalu unduh file siap-import ke Accurate."
)

# ---------------------------------------------------------------------------
# Step 1: pilih LTQ
# ---------------------------------------------------------------------------
st.header("1. Pilih Cabang LTQ")
nama_list = [c["nama"] for c in CUSTOMERS]
selected_nama = st.selectbox("Nama Customer", nama_list)
selected_customer = next(c for c in CUSTOMERS if c["nama"] == selected_nama)
customer_no = selected_customer["id"]
area = selected_customer["area"]
warehouse_name = WAREHOUSE_MAP[area]
number_label = f"LTQ {area.lower()}"

col1, col2 = st.columns(2)
col1.metric("Customer No", customer_no)
col2.metric("Gudang", warehouse_name)

lookup = build_lookup(area)
n_terdaftar = sum(1 for v in lookup.values() if v["accurate"])
n_kosong = len(lookup) - n_terdaftar
st.info(
    f"Tabel konversi cabang **{area}** dimuat: {len(lookup)} nama produk SIPP "
    f"({n_terdaftar} sudah punya padanan Accurate, {n_kosong} masih kosong)."
)

with st.expander(f"Lihat tabel konversi lengkap — {area}"):
    preview_df = pd.DataFrame(
        [(sipp, acc if acc else "(kosong)") for sipp, acc in CONVERSION_TABLES.get(area, [])],
        columns=["Nama Produk di SIPP", "Nama Produk di Accurate"],
    )
    st.dataframe(preview_df, use_container_width=True, hide_index=True)

with st.expander("Lihat master barang LTQ (nama, kode & satuan Accurate)"):
    unit_preview_df = pd.DataFrame(
        MASTER_BARANG_LTQ,
        columns=["Kategori Barang", "Kode Barang", "Nama Barang", "Nama Satuan", "Harga Jual Default"],
    )
    st.dataframe(unit_preview_df, use_container_width=True, hide_index=True)
    st.caption(
        "Diseragamkan dengan daftar barang & jasa Pustaka EKRAF dan USTADZ "
        "per 19 Des 2026 (50 barang) + RISALAH MODEL BARU. Nama, kode, dan satuan di template "
        "semuanya diambil dari master ini."
    )

# ---------------------------------------------------------------------------
# Step 2: upload file laporan penjualan
# ---------------------------------------------------------------------------
st.header("2. Upload File Laporan Penjualan (.pdf / .xlsx)")
uploaded = st.file_uploader(
    "Pilih file laporan penjualan fasilitas belajar (PDF seperti "
    "Laporan_Fasilitas_Belajar_LTQ_KARAMAT_15-21_NOV.pdf, atau Excel)",
    type=["pdf", "xlsx", "xls"], key="ltq_upload",
)

if uploaded is not None:
    if uploaded.name.lower().endswith(".pdf"):
        try:
            # PDF: tabel transaksi dibaca dari garis bingkainya; tabel
            # ringkasan (Total Qty/Tunai/Transfer) hanya untuk cek total.
            raw_df, meta = parse_laporan_ltq_pdf(uploaded)
        except ValueError as e:
            st.error(str(e))
            st.stop()

        info = f"{meta['jumlah_baris']} baris transaksi"
        if meta.get("periode"):
            info += f" • Periode {meta['periode']}"
        info += f" • Total Rp{meta['total_subtotal']:,.0f}"
        st.info(info)
        for label in ("grand_total", "total_keseluruhan"):
            if meta.get(label) is not None and abs(meta[label] - meta["total_subtotal"]) > 0.5:
                st.warning(
                    "Jumlah Subtotal baris transaksi "
                    f"(Rp{meta['total_subtotal']:,.0f}) tidak sama dengan "
                    f"{label.replace('_', ' ').title()} di PDF "
                    f"(Rp{meta[label]:,.0f}) — cek lagi file-nya sebelum import."
                )
        # Nama cabang tidak tertulis di isi PDF, hanya di nama file.
        nama_file = uploaded.name.upper().replace("_", " ").replace("-", " ")
        cabang_lain = [
            c["area"] for c in CUSTOMERS
            if c["area"] != area and c["area"].upper() in nama_file
        ]
        if cabang_lain:
            st.warning(
                f"Nama file menyebut cabang {cabang_lain[0]}, tapi cabang yang "
                f"dipilih di atas adalah {area}. Pastikan pilihan cabangnya "
                "sudah benar sebelum download hasil konversi."
            )
    else:
        try:
            raw_df = pd.read_excel(uploaded)
        except Exception as e:
            st.error(f"Gagal membaca file: {e}")
            st.stop()

    st.write("Preview data mentah:")
    st.dataframe(raw_df.head(20), use_container_width=True)

    col_tanggal = find_column(raw_df, ["Tanggal", "No Transaksi"])
    col_item = find_column(raw_df, ["Nama Item"])
    col_qty = find_column(raw_df, ["Qty"])
    col_subtotal = find_column(raw_df, ["Subtotal (Rp)", "Subtotal"])
    col_petugas = find_column(raw_df, ["Petugas"])
    col_santri = find_column(raw_df, ["Nama Santri"])

    missing = [
        name for name, col in [
            ("Tanggal / No Transaksi", col_tanggal), ("Nama Item", col_item),
            ("Qty", col_qty), ("Subtotal (Rp)", col_subtotal),
            ("Petugas", col_petugas), ("Nama Santri", col_santri),
        ] if col is None
    ]
    if missing:
        st.error(
            "Kolom berikut tidak ditemukan di file input: "
            + ", ".join(missing)
            + ". Pastikan nama kolom sesuai laporan (Tanggal, Nama Item, Qty, "
              "Subtotal (Rp), Petugas, Nama Santri)."
        )
        st.stop()

    df = raw_df[[col_tanggal, col_item, col_qty, col_subtotal, col_petugas, col_santri]].copy()
    df.columns = ["Tanggal", "NamaItem", "Qty", "Subtotal", "Petugas", "NamaSantri"]

    def parse_qty(v):
        if pd.isna(v):
            return 0
        s = str(v)
        m = re.search(r"[\d.,]+", s)
        if not m:
            return 0
        return float(m.group(0).replace(",", "").replace(".", "") if "," in s else m.group(0))

    def parse_rupiah(v):
        if pd.isna(v):
            return 0
        # Kalau sudah numerik (int/float) dari Excel, langsung pakai apa
        # adanya. JANGAN di-str() dulu, karena str(8000.0) == "8000.0" dan
        # kalau titik desimalnya ikut di-strip nanti jadi "80000" (nol
        # kebawa nambah). Ini penyebab bug subtotal 8000 -> 80000.
        if isinstance(v, (int, float)):
            return float(v)
        s = str(v).strip()
        # String dengan pemisah ribuan ala Indonesia, misal "8.000" atau
        # "8,000" -> buang semua titik/koma karena di sini fungsinya
        # sebagai pemisah ribuan, bukan desimal.
        s = re.sub(r"[.,]", "", s)
        s = re.sub(r"[^\d]", "", s)
        return float(s) if s else 0

    df["Qty"] = df["Qty"].apply(parse_qty)
    df["Subtotal"] = df["Subtotal"].apply(parse_rupiah)
    df["Tanggal"] = pd.to_datetime(df["Tanggal"], errors="coerce", dayfirst=True)
    df = df.dropna(subset=["Tanggal"])
    df["NamaItem"] = df["NamaItem"].astype(str).str.strip()
    df["Petugas"] = df["Petugas"].astype(str).str.strip().replace({"nan": ""})
    df["NamaSantri"] = df["NamaSantri"].astype(str).str.strip().replace({"nan": ""})

    # ITEM:ITEM NOTES dibentuk PER BARIS transaksi asli.
    def make_notes(row):
        return f"Petugas: {row['Petugas']} ; Nama Santri: {row['NamaSantri']}"

    df["ItemNotes"] = df.apply(make_notes, axis=1)

    # TIDAK ada penjumlahan/grouping lagi — Qty & Subtotal murni dipindah
    # apa adanya dari tiap baris input (1 baris input = 1 baris output).
    grouped = df.sort_values(["Tanggal", "NamaItem"]).reset_index(drop=True)

    # ITEM:UNITPRICE = Subtotal (Rp) / Qty per baris (bukan dari Harga Satuan
    # lagi, karena Harga Satuan tidak berubah walau ada diskon -> selisih)
    grouped["UnitPrice"] = grouped.apply(
        lambda r: (r["Subtotal"] / r["Qty"]) if r["Qty"] else 0, axis=1
    )

    # -----------------------------------------------------------------
    # Step 3: Cocokkan Nama Item (SIPP) -> Nama Accurate, pakai tabel cabang
    # -----------------------------------------------------------------
    st.header("3. Cocokkan Nama Item ➜ Nama Produk Accurate")
    st.caption(
        f"Sistem mencocokkan nama item di laporan dengan tabel konversi cabang **{area}** "
        "yang sudah ditanam di aplikasi. Item yang di tabel konversi belum punya "
        "'Nama Produk di Accurate' (kosong), atau tidak ditemukan sama sekali di "
        "tabel konversi, otomatis ditandai TIDAK TERDAFTAR dan masuk ke sheet Unregistered."
    )

    unique_items = sorted(grouped["NamaItem"].unique())

    guesses = {}
    guess_notes = {}
    for item in unique_items:
        key = normalize(item)
        entry = lookup.get(key)
        accurate_name, sumber = guess_accurate_name(
            item, entry["accurate"] if entry else None
        )
        if accurate_name:
            guesses[item] = accurate_name
            if sumber == "tabel":
                guess_notes[item] = (
                    f"Otomatis via tabel konversi {area}: {entry['sipp']} → {accurate_name} "
                    f"(kode {master_item(accurate_name)[1]})"
                )
            else:
                guess_notes[item] = (
                    f"Nama item sama dengan nama barang master: {accurate_name} "
                    f"(kode {master_item(accurate_name)[1]})"
                )
            continue
        guesses[item] = None
        if entry is None:
            guess_notes[item] = (
                f"Nama item tidak ditemukan di tabel konversi cabang {area} "
                "dan tidak ada di master daftar barang Pustaka EKRAF/USTADZ"
            )
        elif not entry["accurate"]:
            guess_notes[item] = (
                f"Belum ada 'Nama Produk di Accurate' di tabel konversi cabang {area} "
                "dan nama item tidak ada di master daftar barang"
            )
        else:
            guess_notes[item] = (
                f"Padanan tabel konversi {area} ({entry['accurate']}) tidak ada di "
                "master daftar barang Pustaka EKRAF/USTADZ"
            )

    # opsi selectbox: semua Nama Barang di master, supaya
    # pilihan manual pun selalu nama resmi Accurate.
    accurate_options = sorted(
        (nama for _, _, nama, _, _ in MASTER_BARANG_LTQ), key=str.casefold
    )
    mapping_options = [UNREGISTERED_LABEL] + accurate_options

    mapping_df = pd.DataFrame({
        "Nama Item (dari file)": unique_items,
        "Nama Produk Accurate": [guesses[item] if guesses[item] else UNREGISTERED_LABEL for item in unique_items],
        "Catatan Otomatis": [guess_notes[item] for item in unique_items],
    })

    not_found = [item for item in unique_items if guesses[item] is None]
    if not_found:
        st.warning(
            f"Ada {len(not_found)} item yang otomatis ditandai TIDAK TERDAFTAR "
            "(lihat kolom 'Catatan Otomatis'). Silakan pilih manual di tabel bila kodenya memang ada."
        )

    edited_mapping = st.data_editor(
        mapping_df,
        column_config={
            "Nama Produk Accurate": st.column_config.SelectboxColumn(
                "Nama Produk Accurate", options=mapping_options, required=True
            ),
            "Catatan Otomatis": st.column_config.TextColumn("Catatan Otomatis", disabled=True),
        },
        disabled=["Nama Item (dari file)", "Catatan Otomatis"],
        use_container_width=True,
        hide_index=True,
        key="mapping_editor",
    )

    item_to_accurate = {}
    unregistered_items = set()
    for _, row in edited_mapping.iterrows():
        val = row["Nama Produk Accurate"]
        if val == UNREGISTERED_LABEL:
            unregistered_items.add(row["Nama Item (dari file)"])
        else:
            item_to_accurate[row["Nama Item (dari file)"]] = val

    # Cek harga satuan laporan vs harga jual default master. Harga di
    # template tetap harga laporan (Subtotal/Qty); ini hanya peringatan
    # supaya selisihnya kelihatan sebelum import.
    beda_harga = []
    for item in unique_items:
        accurate_name = item_to_accurate.get(item)
        master = master_item(accurate_name) if accurate_name else None
        if not master:
            continue
        harga_master = master[4]
        for harga_laporan in sorted(grouped.loc[grouped["NamaItem"] == item, "UnitPrice"].unique()):
            if harga_laporan > 0 and abs(harga_laporan - harga_master) > 0.5:
                beda_harga.append(
                    f"{item} → {master[2]} (kode {master[1]}): harga laporan "
                    f"Rp{harga_laporan:,.0f}, harga master Rp{harga_master:,.0f}"
                )
    if beda_harga:
        st.warning(
            "Harga satuan di laporan berbeda dari harga jual default master "
            "daftar barang (template tetap memakai harga laporan):\n- "
            + "\n- ".join(beda_harga)
        )

    # ---------------------------------------------------------------------
    # Step 4: generate output utama (Template Accurate, kolom lengkap)
    # ---------------------------------------------------------------------
    st.header("4. Hasil Konversi")

    output_rows = []
    for tanggal, sub in grouped.groupby("Tanggal"):
        sub_terdaftar = sub[~sub["NamaItem"].isin(unregistered_items)]
        if sub_terdaftar.empty:
            continue

        mmYY = tanggal.strftime("%m%y")
        dd = str(tanggal.day)
        number = f"Pustaka.{number_label}.{mmYY}.{dd}"
        date_str = tanggal.strftime("%d-%m-%Y")

        # Setiap baris item dalam grup (tanggal) yang sama tetap diisi
        # CUSTOMER NO / NUMBER / BRANCH / DATE-nya (tidak dikosongkan lagi).
        for _, r in sub_terdaftar.iterrows():
            accurate_name = item_to_accurate.get(r["NamaItem"])
            kode_produk = PRODUCT_CODE_MAP.get(normalize(accurate_name)) if accurate_name else None

            row = {h: None for h in OUTPUT_HEADERS}
            row["CUSTOMER NO"] = customer_no
            row["NUMBER"] = number
            row["BRANCH"] = "EKRAF"
            row["DATE"] = date_str
            row["ITEM:ITEM NO"] = kode_produk if kode_produk else accurate_name
            row["ITEM:NAME"] = canonical_accurate_name(accurate_name) or accurate_name
            row["ITEM:QUANTITY"] = r["Qty"]
            row["ITEM:UNITPRICE"] = r["UnitPrice"]
            row["ITEM:UNIT"] = get_unit(accurate_name, kode_produk)
            row["ITEM:WAREHOUSE NAME "] = warehouse_name
            row["ITEM:ITEM NOTES"] = r["ItemNotes"]
            row["ITEM:DEPT NAME"] = "EKRAF"
            output_rows.append(row)
    out_df = pd.DataFrame(output_rows, columns=OUTPUT_HEADERS)

    st.subheader("4a. Sheet Template (siap import ke Accurate)")
    st.caption(
        "Catatan: kolom yang tampil kosong di bawah ini memang sengaja dikosongkan "
        "(bukan teks \"None\") — saat di-export ke Excel, sel-sel ini akan benar-benar kosong. "
        "CUSTOMER NO, NUMBER, BRANCH, dan DATE diisi di setiap baris item (tidak digabung/dikosongkan). "
        "ITEM:UNITPRICE dihitung dari Subtotal (Rp) ÷ Qty (bukan Harga Satuan), supaya diskon ikut terhitung. "
        "ITEM:UNIT diambil dari tabel satuan per produk (bukan hardcode lagi), supaya nilainya konsisten "
        "dan tidak tercampur pcs/PCS/PCs yang menyebabkan gagal import. "
        "ITEM:ITEM NOTES diisi dari kolom Petugas & Nama Santri, format: "
        "\"Petugas: <nama> ; Nama Santri: <nama>\"."
    )
    st.dataframe(out_df.fillna(""), use_container_width=True)

    # ---------------------------------------------------------------------
    # Step 4b: sheet Unregistered
    # ---------------------------------------------------------------------
    unregistered_rows = []
    if unregistered_items:
        unreg_df = grouped[grouped["NamaItem"].isin(unregistered_items)].sort_values(
            ["Tanggal", "NamaItem"]
        )
        for _, r in unreg_df.iterrows():
            unregistered_rows.append({
                "Tanggal": r["Tanggal"].strftime("%d-%m-%Y"),
                "Nama Item": r["NamaItem"],
                "Qty": r["Qty"],
                "Subtotal (Rp)": r["Subtotal"],
                "Catatan": guess_notes.get(r["NamaItem"], "Ditandai manual sebagai TIDAK TERDAFTAR"),
            })

    unreg_out_df = pd.DataFrame(unregistered_rows, columns=UNREGISTERED_HEADERS)

    st.subheader("4b. Sheet Unregistered (item belum terdaftar)")
    if unreg_out_df.empty:
        st.success("Semua item sudah terpetakan ke Nama Produk Accurate. Tidak ada item unregistered. 🎉")
    else:
        st.warning(
            f"Ada {len(unreg_out_df)} baris item yang belum terdaftar / belum dipetakan. "
            "Baris-baris ini TIDAK ikut masuk ke sheet Template di atas."
        )
        st.dataframe(unreg_out_df, use_container_width=True)

    # ---------------------------------------------------------------------
    # Step 5: download — satu file, dua sheet (Template + Unregistered)
    # ---------------------------------------------------------------------
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        out_df.to_excel(writer, index=False, sheet_name="Template")
        unreg_out_df.to_excel(writer, index=False, sheet_name="Unregistered")
    buf.seek(0)

    st.download_button(
        "⬇️ Download File Template Accurate + Unregistered (.xlsx)",
        data=buf,
        file_name=f"Template_Accurate_{area.replace(' ', '')}_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("Silakan upload file laporan penjualan (.pdf / .xlsx) untuk melanjutkan.")
