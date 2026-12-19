import io
import unittest

import pandas as pd

from validasi_ltq import (bandingkan, deteksi_area_dari_nama_file,
                          normalisasi_accurate, normalisasi_pdf, parse_angka)

TABLES = {
    "Cibatu": [("RAPOT ANAK", "RAPOT ANAK")],
    "Citamiang": [("RAPOT ANAK", "RAPOT ANAK")],
    "Karamat": [
        ("BUKU MENULIS HIJAIYYAH", "BUKU MENULIS HIJAIYYAH"),
        ("RISALAH MODEL BARU", "RISALAH MODEL BARU"),
        ("RAPOT ANAK", "RAPOT ANAK"),
    ]
}

DF_PDF = pd.DataFrame([
    {"Tanggal": "15-11-2026", "Nama Item": "BUKU MENULIS HIJAIYYAH", "Qty": "2 pcs", "Subtotal": "24,000"},
    {"Tanggal": "15-11-2026", "Nama Item": "RAPOT ANAK", "Qty": "1 pcs", "Subtotal": "8,000"},
    {"Tanggal": "16-11-2026", "Nama Item": "RISALAH MODEL BARU", "Qty": "1 pcs", "Subtotal": "42,000"},
])


def file_accurate(rows, header=("No. Faktur", "Tanggal Faktur", "Kode Barang",
                                 "Nama Barang", "Kuantitas", "Harga Satuan", "Total Harga")):
    buf = io.BytesIO()
    raw = pd.DataFrame([["Laporan Faktur Penjualan"], [None], list(header)] + rows)
    raw.to_excel(buf, index=False, header=False, sheet_name="Faktur")
    return buf.getvalue()


class TestValidasiLtq(unittest.TestCase):
    def test_parse_angka(self):
        self.assertEqual(parse_angka("8.000"), 8000)
        self.assertEqual(parse_angka("8,000"), 8000)
        self.assertEqual(parse_angka("2 pcs"), 2)
        self.assertEqual(parse_angka(42000), 42000)
        self.assertEqual(parse_angka("-"), 0)

    def test_cocok_semua_dengan_alias_hijaiyah(self):
        acc, info = normalisasi_accurate(file_accurate([
            ["Pustaka.LTQ karamat.1126.15", "15-11-2026", "100045", "BUKU HIJAIYAH", 2, 12000, 24000],
            ["Pustaka.LTQ karamat.1126.15", "15-11-2026", "RAPOT ANAK", "RAPOT ANAK", 1, 8000, 8000],
            ["Pustaka.LTQ karamat.1126.16", "16-11-2026", "RISALAH MODEL BARU", "RISALAH MODEL BARU", 1, 42000, 42000],
            [None, None, None, "GRAND TOTAL", None, None, 74000],
        ]), "accurate.xlsx", "Karamat", TABLES)
        hasil = bandingkan(normalisasi_pdf(DF_PDF, "Karamat", TABLES), acc)
        self.assertTrue(hasil["ringkasan"]["cocok"])
        self.assertEqual(hasil["ringkasan"]["nilai_pdf"], 74000)
        self.assertTrue(hasil["detail_selisih"].empty)
        self.assertEqual(info["sheet"], "Faktur")

    def test_selisih_dan_belum_masuk(self):
        acc, _ = normalisasi_accurate(file_accurate([
            ["F1", "15-11-2026", "100045", "BUKU HIJAIYAH", 1, 12000, 12000],
            ["F1", "15-11-2026", "RAPOT ANAK", "RAPOT ANAK", 1, 8000, 8000],
        ]), "accurate.xlsx", "Karamat", TABLES)
        hasil = bandingkan(normalisasi_pdf(DF_PDF, "Karamat", TABLES), acc)
        self.assertFalse(hasil["ringkasan"]["cocok"])
        self.assertEqual(hasil["ringkasan"]["selisih_nilai"], -54000)
        status = dict(zip(hasil["per_barang"]["Barang"], hasil["per_barang"]["Status"]))
        self.assertEqual(status["BUKU HIJAIYAH"], "Selisih")
        self.assertEqual(status["RISALAH MODEL BARU"], "Hanya di PDF (belum masuk Accurate)")
        self.assertEqual(status["RAPOT ANAK"], "Cocok")

    def test_format_template_import(self):
        buf = io.BytesIO()
        pd.DataFrame([
            {"NUMBER": "Pustaka.LTQ karamat.1126.15", "DATE": "15-11-2026",
             "ITEM:ITEM NO": "100045", "ITEM:NAME": "BUKU HIJAIYAH",
             "ITEM:QUANTITY": 2, "ITEM:UNITPRICE": 12000},
        ]).to_excel(buf, index=False, sheet_name="Template")
        acc, _ = normalisasi_accurate(buf.getvalue(), "template.xlsx", "Karamat", TABLES)
        self.assertEqual(acc.iloc[0]["Barang"], "BUKU HIJAIYAH")
        self.assertEqual(acc.iloc[0]["Nilai"], 24000)


if __name__ == "__main__":
    unittest.main()


class TestSummaryPerPelanggan(unittest.TestCase):
    def test_summary_per_pelanggan_dan_per_barang(self):
        # Meniru pivot Nenden: Cibatu 30rb, Citamiang 16rb, Karamat 191rb.
        pdf = pd.concat([
            normalisasi_pdf(pd.DataFrame([
                {"Tanggal": "15-11-2026", "Nama Item": "RAPOT ANAK", "Qty": "1", "Subtotal": "30.000"}]),
                "Cibatu", TABLES),
            normalisasi_pdf(pd.DataFrame([
                {"Tanggal": "15-11-2026", "Nama Item": "RAPOT ANAK", "Qty": "2", "Subtotal": "16.000"}]),
                "Citamiang", TABLES),
            normalisasi_pdf(pd.DataFrame([
                {"Tanggal": "15-11-2026", "Nama Item": "RAPOT ANAK", "Qty": "1", "Subtotal": "191.000"}]),
                "Karamat", TABLES),
        ], ignore_index=True)
        buf = io.BytesIO()
        pd.DataFrame([
            {"Nama Pelanggan": "Buku Pustaka di LTQ Cibatu", "Tanggal Faktur": "15-11-2026",
             "Nama Barang": "RAPOT ANAK", "Kuantitas": 1, "Total Harga": 30000},
            {"Nama Pelanggan": "C.00003", "Tanggal Faktur": "15-11-2026",
             "Nama Barang": "RAPOT ANAK", "Kuantitas": 2, "Total Harga": 16000},
            {"Nama Pelanggan": "Buku Pustaka di LTQ Karamat", "Tanggal Faktur": "15-11-2026",
             "Nama Barang": "RAPOT ANAK", "Kuantitas": 1, "Total Harga": 191000},
        ]).to_excel(buf, index=False)
        acc, _ = normalisasi_accurate(buf.getvalue(), "acc.xlsx", "Karamat", TABLES)
        hasil = bandingkan(pdf, acc)
        per_pelanggan = hasil["per_pelanggan"].set_index("Pelanggan")
        self.assertEqual(per_pelanggan.loc["Buku Pustaka di LTQ Cibatu", "Nilai PDF"], 30000)
        self.assertEqual(per_pelanggan.loc["Buku Pustaka di LTQ Citamiang", "Nilai Accurate"], 16000)
        self.assertEqual(per_pelanggan.loc["Buku Pustaka di LTQ Karamat", "Selisih Nilai"], 0)
        self.assertTrue((hasil["per_pelanggan"]["Status"] == "Cocok").all())
        self.assertEqual(hasil["per_barang"].iloc[0]["Nilai PDF"], 237000)


class TestTanpaPilihCabang(unittest.TestCase):
    def test_deteksi_cabang_dari_nama_file(self):
        self.assertEqual(
            deteksi_area_dari_nama_file("Laporan_Fasilitas_Belajar_LTQ_KARAMAT_15-21_NOV.pdf", TABLES),
            "Karamat")
        self.assertEqual(
            deteksi_area_dari_nama_file("LTQ Citamiang desember.pdf", TABLES), "Citamiang")
        self.assertIsNone(deteksi_area_dari_nama_file("laporan.pdf", TABLES))

    def test_pdf_tanpa_cabang_tetap_terpetakan(self):
        pdf = normalisasi_pdf(DF_PDF, None, TABLES)
        self.assertEqual(pdf.iloc[0]["Barang"], "BUKU HIJAIYAH")
        self.assertEqual(pdf.iloc[0]["Pelanggan"], "LTQ (cabang tidak diketahui)")
