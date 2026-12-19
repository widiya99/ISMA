"""Tes parser laporan pembayaran format baru (seperti SDIT.xlsx).

Jalankan: python3 -m unittest discover -s tests
Data di sini contoh buatan, bukan data siswa asli.
"""

import io
import sys
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from laporan_pembayaran import parse_bulan, parse_laporan_pembayaran, parse_nominal


def buat_file_contoh() -> io.BytesIO:
    rows = [
        ["Sekolah :", "SDIT Qu At-Tartil"],
        ["Periode :", "Semua Periode"],
        ["Kelas :", "Semua Kelas"],
        ["Tanggal :", "01-11-2026 s.d. 30-11-2026"],
        [],
        ["No", "No Ref", "Tgl", "Siswa", "NIS", "Angkatan", "Periode",
         "Kelas", "Bulan", "Buku", "PKBM", "DKS", "SPP", "IP", "DB",
         "Metode", "Akun Bank", "Tgl Transfer", "Total"],
        # transfer, SPP 2 bulan sekaligus (baris ke-2 = lanjutan)
        [1, "4179000000001", "02-11-2026", "Siswa Contoh A", "240400001",
         "08", "2026/2027", "3A - Contoh", "11-2026", None, None, 580000,
         520000, None, None, "transfer", "BSI SDIT - 7364770175",
         "02-11-2026", 1620000, "catatan manual", 45000],
        [None, None, None, None, None, None, None, None, "12-2026",
         None, None, None, 520000, None, None, None, None, None, None],
        # cash: Akun Bank & Tgl Transfer placeholder "-"
        [2, "4179000000002", "03-11-2026", "Siswa Contoh B", "240400002",
         "08", "2026/2027", "3A - Contoh", "11-2026", None, None, None,
         520000, None, None, "cash", " - ", "-", 520000],
        [],
        # blok ringkasan — bukan transaksi, harus dibuang
        ["Jenis Tagihan", "Cash", "Transfer", "Total"],
        ["SPP", 520000, 1040000, 1560000],
        ["DKS", 0, 580000, 580000],
        ["Total", 520000, 1620000, 2140000],
        [],
        ["Akun Bank", "Total"],
        ["BSI SDIT - 7364770175", 1620000],
        ["Subtotal Rekening SDIT Qu At-Tartil", None, 1620000],
        ["Total Pembayaran", 2140000],
    ]
    buf = io.BytesIO()
    pd.DataFrame(rows).to_excel(buf, index=False, header=False, sheet_name="SDIT")
    buf.seek(0)
    return buf


class TestParseLaporanPembayaran(unittest.TestCase):
    def setUp(self):
        self.data, self.meta = parse_laporan_pembayaran(buat_file_contoh())

    def test_meta_dan_jumlah_transaksi(self):
        self.assertEqual(self.meta["Sekolah"], "SDIT Qu At-Tartil")
        self.assertEqual(self.meta["_jumlah_transaksi"], 2)

    def test_blok_ringkasan_dan_kolom_catatan_dibuang(self):
        self.assertEqual(len(self.data), 3)  # 2 transaksi + 1 baris lanjutan
        self.assertNotIn("Jenis Tagihan", self.data["No"].astype(str).tolist())
        self.assertEqual(list(self.data.columns)[-1], "Total")
        self.assertFalse(self.data.columns.isna().any())

    def test_baris_lanjutan_dilengkapi_dari_header_transaksi(self):
        lanjutan = self.data.iloc[1]
        self.assertEqual(lanjutan["Siswa"], "Siswa Contoh A")
        self.assertEqual(lanjutan["NIS"], "240400001")
        self.assertEqual(lanjutan["Metode"], "transfer")
        self.assertEqual(lanjutan["Akun Bank"], "BSI SDIT - 7364770175")
        self.assertEqual(lanjutan["Bulan"], "12-2026")  # bulan sendiri, bukan ffill
        self.assertEqual(lanjutan["SPP"], 520000)

    def test_cash_tidak_ketularan_bank_transaksi_sebelumnya(self):
        cash = self.data.iloc[2]
        self.assertEqual(cash["Metode"], "cash")
        self.assertTrue(pd.isna(cash["Akun Bank"]))
        self.assertTrue(pd.isna(cash["Tgl Transfer"]))

    def test_total_produk_sama_dengan_total_pembayaran(self):
        self.assertEqual(self.meta["_total_pembayaran"], 2140000)
        self.assertEqual(self.meta["_total_produk"], 2140000)


class TestParseKecil(unittest.TestCase):
    def test_parse_bulan_mm_yyyy(self):
        self.assertEqual(parse_bulan("11-2026"), pd.Timestamp(2026, 11, 1))
        self.assertEqual(parse_bulan("01-2027"), pd.Timestamp(2027, 1, 1))
        self.assertIsNone(parse_bulan("-"))

    def test_parse_nominal_teks_indonesia(self):
        self.assertEqual(parse_nominal("Rp520.000"), 520000)
        self.assertEqual(parse_nominal("1.100.000,00"), 1100000)
        self.assertEqual(parse_nominal(520000), 520000)


if __name__ == "__main__":
    unittest.main()
