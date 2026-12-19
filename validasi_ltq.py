"""Validasi laporan LTQ: bandingkan laporan PDF dengan data Accurate.

Tujuan: mengecek apakah faktur penjualan yang terbentuk di Accurate sudah
sesuai dengan laporan PDF fasilitas belajar yang di-upload.

Dua sisi dibandingkan dalam bentuk yang sama (tanggal, barang, qty, nilai):
- Sisi PDF    : hasil parse_laporan_ltq_pdf, nama item dipetakan ke nama
                resmi master lewat tabel konversi cabang (sama seperti
                menu LTQ), termasuk BUKU MENULIS HIJAIYYAH -> BUKU HIJAIYAH.
- Sisi Accurate: file Excel/CSV hasil ekspor Accurate. Format kolomnya
                fleksibel, yang dikenali antara lain:
                * template import (NUMBER, DATE, ITEM:ITEM NO,
                  ITEM:QUANTITY, ITEM:UNITPRICE, ITEM:NAME), dan
                * ekspor faktur penjualan (No. Faktur, Tanggal Faktur,
                  Kode Barang, Nama Barang, Kuantitas, Harga Satuan,
                  Total Harga).
                Baris header dicari otomatis di 15 baris pertama tiap
                sheet; baris TOTAL/GRAND TOTAL dibuang.
"""

import ast
import io
import re
from pathlib import Path

import pandas as pd

from master_barang_ltq import (
    MASTER_BY_CODE,
    canonical_accurate_name,
    guess_accurate_name,
    master_item,
    normalize,
)

# Kode lama yang di Accurate sudah diganti barang aktif lain.
KODE_ALIAS = {"100256": "BUKU HIJAIYAH"}


def _literal_dari_ltq_menu(nama, ltq_menu_path=None):
    path = Path(ltq_menu_path or Path(__file__).with_name("ltq_menu.py"))
    tree = ast.parse(path.read_text(encoding="utf-8"))
    for node in tree.body:
        if isinstance(node, ast.Assign) and getattr(node.targets[0], "id", "") == nama:
            return ast.literal_eval(node.value)
    return None


def load_conversion_tables(ltq_menu_path=None):
    """Ambil CONVERSION_TABLES dari ltq_menu.py tanpa menjalankan UI-nya."""
    return _literal_dari_ltq_menu("CONVERSION_TABLES", ltq_menu_path) or {}


def load_customers(ltq_menu_path=None):
    """Daftar pelanggan LTQ (id, nama, area) dari ltq_menu.py."""
    return _literal_dari_ltq_menu("CUSTOMERS", ltq_menu_path) or []


def nama_pelanggan(area):
    return f"Buku Pustaka di LTQ {area}" if area else "LTQ (cabang tidak diketahui)"


def deteksi_area_dari_nama_file(nama_file, conversion_tables=None):
    """Cabang LTQ dari nama file PDF, mis. ..._LTQ_KARAMAT_... -> Karamat."""
    tables = conversion_tables if conversion_tables is not None else load_conversion_tables()
    teks = normalize(str(nama_file).replace("_", " ").replace("-", " "))
    for area in tables:
        if normalize(area) in teks:
            return area
    return None


def _lookup(area, tables):
    """Tabel konversi satu cabang, atau gabungan semua cabang bila area None."""
    if area:
        return {normalize(sipp): acc for sipp, acc in tables.get(area, [])}
    gabungan = {}
    for pairs in tables.values():
        for sipp, acc in pairs:
            if acc:
                gabungan.setdefault(normalize(sipp), acc)
    return gabungan


def _pelanggan_resmi(nilai, area_default, customers=None):
    """Samakan nama/id pelanggan Accurate ke 'Buku Pustaka di LTQ <cabang>'."""
    customers = customers if customers is not None else load_customers()
    teks = str(nilai or "").strip()
    if teks:
        for c in customers:
            if teks == c["id"] or normalize(teks) == normalize(c["nama"]):
                return c["nama"]
        for c in customers:
            if normalize(c["area"]) in normalize(teks):
                return c["nama"]
        return teks
    return nama_pelanggan(area_default) if area_default else nama_pelanggan(None)


def parse_angka(value):
    """'8.000' / '8,000' / '1 pcs' / 8000 -> float; kosong -> 0."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text or text == "-":
        return 0.0
    m = re.search(r"-?[\d.,]+", text)
    if not m:
        return 0.0
    angka = m.group(0)
    # Pemisah ribuan Indonesia: buang titik/koma bila diikuti 3 digit.
    if re.fullmatch(r"-?\d{1,3}([.,]\d{3})+", angka):
        angka = re.sub(r"[.,]", "", angka)
    elif "," in angka and "." not in angka:
        angka = angka.replace(",", ".")
    try:
        return float(angka)
    except ValueError:
        return 0.0


def _identitas_barang(nama=None, kode=None, lookup=None):
    """Kembalikan (kunci, nama_tampil, kode_tampil) untuk satu barang."""
    if kode:
        kode = str(kode).strip()
        if kode in KODE_ALIAS:
            nama_resmi = KODE_ALIAS[kode]
            return normalize(nama_resmi), nama_resmi, master_item(nama_resmi)[1]
        baris = MASTER_BY_CODE.get(normalize(kode))
        if baris:
            return normalize(baris[2]), baris[2], baris[1]
    if nama:
        nama = str(nama).strip()
        dari_tabel = lookup.get(normalize(nama)) if lookup else None
        resmi, _ = guess_accurate_name(nama, dari_tabel)
        if resmi:
            return normalize(resmi), resmi, master_item(resmi)[1]
        return normalize(nama), nama, str(kode).strip() if kode else ""
    return "", "", ""


def normalisasi_pdf(df_pdf, area=None, conversion_tables=None):
    """DataFrame transaksi PDF -> kolom baku Tanggal/Barang/Kode/Qty/Nilai.

    area boleh None (cabang tidak diketahui): mapping memakai gabungan
    tabel konversi semua cabang dan pelanggan ditandai tidak diketahui.
    """
    tables = conversion_tables if conversion_tables is not None else load_conversion_tables()
    lookup = _lookup(area, tables)
    rows = []
    for _, r in df_pdf.iterrows():
        kunci, nama, kode = _identitas_barang(nama=r.get("Nama Item"), lookup=lookup)
        qty = parse_angka(r.get("Qty"))
        nilai = parse_angka(r.get("Subtotal"))
        rows.append({
            "Tanggal": pd.to_datetime(r.get("Tanggal"), errors="coerce", dayfirst=True),
            "Pelanggan": nama_pelanggan(area),
            "Kunci": kunci, "Barang": nama, "Kode": kode,
            "Qty": qty, "Nilai": nilai,
            "NamaAsli": str(r.get("Nama Item") or "").strip(),
        })
    return pd.DataFrame(rows)


_KOLOM = {
    "tanggal": ["DATE", "TANGGAL FAKTUR", "TANGGAL", "TGL FAKTUR", "TGL"],
    "nomor": ["NUMBER", "NO FAKTUR", "NOMOR FAKTUR", "NO. FAKTUR", "FAKTUR"],
    "kode": ["ITEM ITEM NO", "KODE BARANG", "KODE", "ITEM NO", "NO BARANG"],
    "nama": ["ITEM NAME", "NAMA BARANG", "NAMA ITEM", "BARANG", "ITEM"],
    "qty": ["ITEM QUANTITY", "KUANTITAS", "QTY", "JUMLAH", "QUANTITY"],
    "harga": ["ITEM UNITPRICE", "HARGA SATUAN", "HARGA", "UNITPRICE", "UNIT PRICE"],
    "nilai": ["TOTAL HARGA", "SUBTOTAL", "JUMLAH HARGA", "TOTAL", "NILAI", "AMOUNT"],
    "pelanggan": ["NAMA PELANGGAN", "PELANGGAN", "CUSTOMER NO", "CUSTOMER", "ID PELANGGAN"],
}


def _cari_kolom(headers):
    """Petakan nama kolom baku -> indeks kolom di file Accurate."""
    norm = [normalize(h) for h in headers]
    hasil = {}
    for baku, kandidat in _KOLOM.items():
        for k in kandidat:
            if k in norm:
                hasil[baku] = norm.index(k)
                break
    return hasil


def _skor_header(headers):
    kolom = _cari_kolom(headers)
    skor = 0
    if "qty" in kolom:
        skor += 2
    if "nama" in kolom or "kode" in kolom:
        skor += 2
    if "nilai" in kolom or "harga" in kolom:
        skor += 2
    if "tanggal" in kolom:
        skor += 1
    return skor, kolom


def _baca_semua_sheet(file_bytes, nama_file):
    if nama_file.lower().endswith(".csv"):
        for sep in (";", ","):
            try:
                df = pd.read_csv(io.BytesIO(file_bytes), sep=sep, header=None, dtype=object)
                if df.shape[1] > 1:
                    return {"CSV": df}
            except Exception:
                continue
        return {"CSV": pd.read_csv(io.BytesIO(file_bytes), header=None, dtype=object)}
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    return {sheet: xls.parse(sheet, header=None, dtype=object) for sheet in xls.sheet_names}


def normalisasi_accurate(file_bytes, nama_file, area=None, conversion_tables=None):
    """File ekspor Accurate -> (DataFrame baku, info kolom yang terdeteksi)."""
    tables = conversion_tables if conversion_tables is not None else load_conversion_tables()
    lookup = _lookup(area, tables)

    terbaik = None
    for sheet, raw in _baca_semua_sheet(file_bytes, nama_file).items():
        for i in range(min(15, len(raw))):
            skor, kolom = _skor_header(list(raw.iloc[i]))
            if terbaik is None or skor > terbaik[0]:
                terbaik = (skor, sheet, i, kolom, raw)
    skor, sheet, header_row, kolom, raw = terbaik
    if skor < 6 or "qty" not in kolom or ("nama" not in kolom and "kode" not in kolom):
        raise ValueError(
            "Kolom barang/qty/nilai tidak ditemukan di file Accurate. "
            "Pastikan file-nya ekspor faktur penjualan (ada nama/kode barang, "
            "kuantitas, dan total harga) atau file template hasil konversi."
        )

    rows = []
    for _, r in raw.iloc[header_row + 1:].iterrows():
        def ambil(baku):
            return r.iloc[kolom[baku]] if baku in kolom else None

        nama = ambil("nama")
        kode = ambil("kode")
        label = normalize(nama or kode or "")
        if not label or label.startswith("TOTAL") or label.startswith("GRAND TOTAL"):
            continue
        qty = parse_angka(ambil("qty"))
        nilai = parse_angka(ambil("nilai")) if "nilai" in kolom else 0.0
        if not nilai and "harga" in kolom:
            nilai = qty * parse_angka(ambil("harga"))
        kunci, nama_resmi, kode_resmi = _identitas_barang(nama=nama, kode=kode, lookup=lookup)
        if not kunci:
            continue
        rows.append({
            "Tanggal": pd.to_datetime(ambil("tanggal"), errors="coerce", dayfirst=True)
            if "tanggal" in kolom else pd.NaT,
            "Kunci": kunci, "Barang": nama_resmi, "Kode": kode_resmi,
            "Qty": qty, "Nilai": nilai,
            "NamaAsli": str(nama or kode or "").strip(),
            "Pelanggan": _pelanggan_resmi(ambil("pelanggan"), area),
            "Nomor": str(ambil("nomor") or "").strip(),
        })
    if not rows:
        raise ValueError("Tidak ada baris barang yang terbaca di file Accurate.")
    info = {"sheet": sheet, "baris_header": header_row + 1,
            "kolom": {k: str(raw.iloc[header_row].iloc[v]) for k, v in kolom.items()}}
    return pd.DataFrame(rows), info


def _gabung(pdf, acc, kunci_kolom, label_kolom):
    def agg(df, suffix):
        if df.empty:
            return pd.DataFrame(columns=kunci_kolom + [f"Qty{suffix}", f"Nilai{suffix}"])
        return df.groupby(kunci_kolom, dropna=False).agg(
            **{f"Qty{suffix}": ("Qty", "sum"), f"Nilai{suffix}": ("Nilai", "sum")}
        ).reset_index()

    hasil = agg(pdf, " PDF").merge(agg(acc, " Accurate"), on=kunci_kolom, how="outer")
    for c in ["Qty PDF", "Nilai PDF", "Qty Accurate", "Nilai Accurate"]:
        hasil[c] = hasil[c].fillna(0)
    hasil["Selisih Qty"] = hasil["Qty Accurate"] - hasil["Qty PDF"]
    hasil["Selisih Nilai"] = hasil["Nilai Accurate"] - hasil["Nilai PDF"]

    def status(r):
        if r["Qty PDF"] == 0 and r["Nilai PDF"] == 0:
            return "Hanya di Accurate"
        if r["Qty Accurate"] == 0 and r["Nilai Accurate"] == 0:
            return "Hanya di PDF (belum masuk Accurate)"
        if abs(r["Selisih Qty"]) < 0.001 and abs(r["Selisih Nilai"]) < 0.5:
            return "Cocok"
        return "Selisih"

    hasil["Status"] = hasil.apply(status, axis=1)
    return hasil.rename(columns=dict(zip(kunci_kolom, label_kolom)))


def bandingkan(pdf, acc):
    """Hasil validasi: ringkasan, per tanggal, per barang, detail selisih."""
    ringkasan = {
        "baris_pdf": len(pdf), "baris_accurate": len(acc),
        "qty_pdf": float(pdf["Qty"].sum()), "qty_accurate": float(acc["Qty"].sum()),
        "nilai_pdf": float(pdf["Nilai"].sum()), "nilai_accurate": float(acc["Nilai"].sum()),
    }
    ringkasan["selisih_qty"] = ringkasan["qty_accurate"] - ringkasan["qty_pdf"]
    ringkasan["selisih_nilai"] = ringkasan["nilai_accurate"] - ringkasan["nilai_pdf"]
    ringkasan["cocok"] = abs(ringkasan["selisih_qty"]) < 0.001 and abs(ringkasan["selisih_nilai"]) < 0.5

    per_barang = _gabung(pdf, acc, ["Kode", "Barang"], ["Kode", "Barang"])
    per_barang = per_barang.sort_values(["Status", "Barang"]).reset_index(drop=True)

    for df in (pdf, acc):
        if "Pelanggan" not in df.columns:
            df["Pelanggan"] = ""
    per_pelanggan = _gabung(pdf, acc, ["Pelanggan"], ["Pelanggan"])
    per_pelanggan = per_pelanggan.sort_values("Pelanggan").reset_index(drop=True)

    if pdf["Tanggal"].notna().any() and acc["Tanggal"].notna().any():
        pdf_t = pdf.assign(Tanggal=pdf["Tanggal"].dt.normalize())
        acc_t = acc.assign(Tanggal=acc["Tanggal"].dt.normalize())
        per_tanggal = _gabung(pdf_t, acc_t, ["Tanggal"], ["Tanggal"])
        per_tanggal = per_tanggal.sort_values("Tanggal").reset_index(drop=True)
        detail = _gabung(pdf_t, acc_t, ["Tanggal", "Kode", "Barang"],
                          ["Tanggal", "Kode", "Barang"])
        detail = detail[detail["Status"] != "Cocok"].sort_values(
            ["Tanggal", "Barang"]).reset_index(drop=True)
    else:
        per_tanggal = pd.DataFrame()
        detail = per_barang[per_barang["Status"] != "Cocok"].reset_index(drop=True)

    return {"ringkasan": ringkasan, "per_tanggal": per_tanggal,
            "per_barang": per_barang, "per_pelanggan": per_pelanggan,
            "detail_selisih": detail}
