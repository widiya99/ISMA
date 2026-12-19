"""Tes parser laporan fasilitas belajar LTQ format PDF.

Jalankan: python3 -m unittest discover -s tests
Data di sini contoh buatan mengikuti format PDF aslinya.
"""

import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from laporan_ltq import build_dataframe

HEADER = ["No", "No Transaksi", "Tanggal", "Tgl Transfer", "Petugas",
          "Nama Santri", "Nama Item", "Qty", "Harga Satuan", "Subtotal", "Ket"]


def tabel_contoh():
    transaksi = [
        HEADER,
        ["1", "04603-65", "15 - 11 - 2026", "-", "Siti Mariyam", "admin",
         "MUTABAAH DEWASA", "1 pcs", "8,000", "8,000", "Tunai"],
        ["2", "04708-65T", "20 - 11 - 2026", "20-11-2026", "Siti Mariyam",
         "admin", "Buku Ayat Ghorib", "5 pcs", "18,000", "90,000", "Transfer"],
        ["GRAND TOTAL", None, None, None, None, None, None, None, None,
         "98,000", ""],
    ]
    ringkasan = [
        ["No", "Nama Item", "Total Qty", "Tunai", "Transfer", "Total"],
        ["1", "Buku Ayat Ghorib", "5 pcs", "0", "90,000", "90,000"],
        ["2", "MUTABAAH DEWASA", "1 pcs", "8,000", "0", "8,000"],
        ["TOTAL KESELURUHAN", None, None, "8,000", "90,000", "98,000"],
    ]
    return [transaksi, ringkasan]


class TestBuildDataframe(unittest.TestCase):
    def setUp(self):
        self.data, self.meta = build_dataframe(
            tabel_contoh(),
            ["LAPORAN PENJUALAN FASILITAS BELAJAR\nTanggal : 15-11-2026 s/d 21-11-2026"],
        )

    def test_hanya_baris_transaksi_yang_diambil(self):
        self.assertEqual(len(self.data), 2)
        self.assertEqual(list(self.data["Nama Item"]),
                         ["MUTABAAH DEWASA", "Buku Ayat Ghorib"])

    def test_tanggal_dinormalisasi_dan_placeholder_dikosongkan(self):
        self.assertEqual(self.data.iloc[0]["Tanggal"], "15-11-2026")
        self.assertIsNone(self.data.iloc[0]["Tgl Transfer"])
        self.assertEqual(self.data.iloc[1]["Tgl Transfer"], "20-11-2026")

    def test_total_cek_silang(self):
        self.assertEqual(self.meta["periode"], "15-11-2026 s/d 21-11-2026")
        self.assertEqual(self.meta["total_subtotal"], 98000)
        self.assertEqual(self.meta["grand_total"], 98000)
        self.assertEqual(self.meta["total_keseluruhan"], 98000)
        self.assertEqual(self.meta["total_tunai"], 8000)
        self.assertEqual(self.meta["total_transfer"], 90000)

    def test_tanpa_tabel_transaksi_error(self):
        with self.assertRaises(ValueError):
            build_dataframe([[["No", "Nama Item", "Total Qty", "Tunai",
                               "Transfer", "Total"]]])


if __name__ == "__main__":
    unittest.main()
