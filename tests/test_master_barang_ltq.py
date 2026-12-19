import ast
import unittest
from pathlib import Path

from master_barang_ltq import (
    MASTER_BARANG_LTQ,
    canonical_accurate_name,
    get_unit,
    guess_accurate_name,
    master_item,
    normalize,
)


class TestMasterBarangLtq(unittest.TestCase):
    def test_master_51_barang_tanpa_duplikat(self):
        assert len(MASTER_BARANG_LTQ) == 51
        assert len({normalize(kode) for _, kode, _, _, _ in MASTER_BARANG_LTQ}) == 51
        assert len({normalize(nama) for _, _, nama, _, _ in MASTER_BARANG_LTQ}) == 51
        kategori = [k for k, _, _, _, _ in MASTER_BARANG_LTQ]
        assert kategori.count("Pustaka Ekraf") == 29
        assert kategori.count("Pustaka Ustadz") == 22  # 21 dari daftar + RISALAH MODEL BARU


    def test_kode_dan_satuan_persis_master(self):
        # 100256 non-aktif di Accurate -> dipetakan ke BUKU HIJAIYAH 100045
        assert master_item("BUKU MENULIS HIJAIYYAH")[1] == "100045"
        assert get_unit("BUKU HIJAIYAH", "100045") == "PCS"
        assert master_item("Buku Prestasi Iqra SDIT")[1] == "100174"
        assert get_unit("Buku Prestasi Iqra SDIT", "100174") == "PCS"
        assert master_item("Buku Pintar Prestasi Taud")[1] == "BUKU PINTAR TAUD"
        assert master_item("Kartu Infak")[1] == "100101"
        assert get_unit("MEJA LEKAR", "MEJA LEKAR") == "bh"
        assert master_item("RISALAH")[4] == 38000
        assert master_item("RISALAH MODEL BARU") == (
            "Pustaka Ustadz", "RISALAH MODEL BARU", "RISALAH MODEL BARU", "pcs", 42000)


    def test_alias_lama_jadi_nama_resmi_master(self):
        assert canonical_accurate_name("Buku Pintar") == "Buku Prestasi Iqra SDIT"
        assert canonical_accurate_name("BUKU PINTAR TAUD") == "Buku Pintar Prestasi Taud"
        assert canonical_accurate_name("BUKU MENULIS HIJAIYYAH") == "BUKU HIJAIYAH"
        assert canonical_accurate_name("juz amma 30") == "Juz amma 30"
        assert canonical_accurate_name("RISALAH MODEL BARU") == "RISALAH MODEL BARU"
        # Tidak ada di master -> tidak boleh masuk template.
        assert canonical_accurate_name("BARANG TIDAK ADA") is None


    def test_tebakan_mapping(self):
        assert guess_accurate_name("BUKU MENULIS JUZ 30", "BUKU MENULIS JUZ 30") == (
            "BUKU MENULIS JUZ 30", "tabel")
        assert guess_accurate_name("BUKU MENULIS HIJAIYYAH", "BUKU MENULIS HIJAIYYAH") == (
            "BUKU HIJAIYAH", "tabel")
        assert guess_accurate_name("RISALAH MODEL BARU", None) == (
            "RISALAH MODEL BARU", "master")


    def test_semua_target_tabel_konversi_ada_di_master(self):
        src = Path(__file__).resolve().parent.parent / "ltq_menu.py"
        tree = ast.parse(src.read_text())
        tables = None
        for node in tree.body:
            if isinstance(node, ast.Assign) and getattr(node.targets[0], "id", "") == "CONVERSION_TABLES":
                tables = ast.literal_eval(node.value)
        assert tables
        for area, pairs in tables.items():
            for sipp, accurate in pairs:
                if accurate:
                    assert canonical_accurate_name(accurate), (area, sipp, accurate)
