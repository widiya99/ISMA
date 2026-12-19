import io
import unittest

import pandas as pd

from validasi_ltq import bandingkan, normalisasi_accurate, normalisasi_pdf, parse_angka

TABLES = {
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
