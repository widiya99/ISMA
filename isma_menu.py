import io
import re
from datetime import datetime

import pandas as pd
import streamlit as st

from laporan_pembayaran import parse_bulan, parse_laporan_pembayaran, parse_tanggal

# ---------------------------------------------------------------------------
# Header kolom TEMPLATE Accurate — Faktur Penjualan (urutan harus persis)
# ---------------------------------------------------------------------------
TEMPLATE_HEADERS = [
    "CUSTOMER NO", "NUMBER", "BRANCH", "DATE", "TAXABLE", "ADDRESS",
    "TOTAL INCLUDING VAT", "TAX INVOICE NUMBER", "ADVANCE INVOICE",
    "INVOICE DISCOUNT (%)", "INVOICE DISCOUNT (Rp)", "DESCRIPTION", "PO NO",
    "SHIPPING", "SHIPPING DATE", "FOB", "PAYMENT TERMS", "DUE DATE",
    "PAYING BANK", "PAYMENT VALUE",
    "CUSTOM CHARACTER 1", "CUSTOM CHARACTER 2", "CUSTOM CHARACTER 3",
    "CUSTOM CHARACTER 4", "CUSTOM CHARACTER 5", "CUSTOM CHARACTER 6",
    "CUSTOM CHARACTER 7", "CUSTOM CHARACTER 8", "CUSTOM CHARACTER 9",
    "CUSTOM CHARACTER 10",
    "CUSTOM NUMBER 1", "CUSTOM NUMBER 2", "CUSTOM NUMBER 3", "CUSTOM NUMBER 4",
    "CUSTOM NUMBER 5", "CUSTOM NUMBER 6", "CUSTOM NUMBER 7", "CUSTOM NUMBER 8",
    "CUSTOM NUMBER 9", "CUSTOM NUMBER 10",
    "CUSTOM DATE 1", "CUSTOM DATE 2",
    "VA NUMBER", "ACCOUNT RECEIVABLE NUMBER", "PAYMENT WITH UNIQUE CODE",
    "SUB COMPANY CODE",
    "ITEM:ITEM NO", "ITEM:QUANTITY", "ITEM:UNITPRICE", "ITEM:UNIT",
    "ITEM:WAREHOUSE NAME ", "ITEM:NAME",
    "ITEM:ITEM DISCOUNT (%)", "ITEM:ITEM DISCOUNT (RP)", "ITEM:ITEM NOTES",
    "ITEM:SALESMAN ID", "ITEM:DEPT NAME", "ITEM:PROJECT NO",
    "ITEM:CUSTOM CHARACTER 1", "ITEM:CUSTOM CHARACTER 2", "ITEM:CUSTOM CHARACTER 3",
    "ITEM:CUSTOM CHARACTER 4", "ITEM:CUSTOM CHARACTER 5", "ITEM:CUSTOM CHARACTER 6",
    "ITEM:CUSTOM CHARACTER 7", "ITEM:CUSTOM CHARACTER 8", "ITEM:CUSTOM CHARACTER 9",
    "ITEM:CUSTOM CHARACTER 10", "ITEM:CUSTOM CHARACTER 11", "ITEM:CUSTOM CHARACTER 12",
    "ITEM:CUSTOM CHARACTER 13", "ITEM:CUSTOM CHARACTER 14", "ITEM:CUSTOM CHARACTER 15",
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
    "EXPENSE:EXPENSE NOTE", "EXPENSE:DEPT NAME", "EXPENSE:PROJECT NO",
    "EXPENSE:FINANCIAL CATEGORY 1", "EXPENSE:FINANCIAL CATEGORY 2",
    "EXPENSE:FINANCIAL CATEGORY 3", "EXPENSE:FINANCIAL CATEGORY 4",
    "EXPENSE:FINANCIAL CATEGORY 5", "EXPENSE:FINANCIAL CATEGORY 6",
    "EXPENSE:FINANCIAL CATEGORY 7", "EXPENSE:FINANCIAL CATEGORY 8",
    "EXPENSE:FINANCIAL CATEGORY 9", "EXPENSE:FINANCIAL CATEGORY 10",
    "EXPENSE:SALES ORDER NO",
]

# ---------------------------------------------------------------------------
# Header kolom TEMPLATE PAYMENT Accurate — Template Pelunasan (urutan harus
# persis). Dipakai untuk menghasilkan file pelunasan/piutang siap-import.
# ---------------------------------------------------------------------------
PAYMENT_HEADERS = [
    "CUSTOMER NO", "NUMBER", "BRANCH", "DATE", "EXPENSE ACCOUNT NO",
    "DESCRIPTION", "PAYMENT TOTAL", "PAYMENT NUMBER", "PAYMENT VALUE",
    "PAYING BANK", "DISCOUNT ACCOUNT NO", "TOTAL DISCOUNT",
]


def empty_row():
    return {h: None for h in TEMPLATE_HEADERS}


def normalize(s: str) -> str:
    s = str(s).upper()
    s = re.sub(r"[^A-Z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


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


def to_excel_bytes(df: pd.DataFrame, sheet_name: str) -> io.BytesIO:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
    buf.seek(0)
    return buf


# ---------------------------------------------------------------------------
# Tabel konversi No Akun (Bank untuk transfer, Kas untuk cash) — dipakai
# untuk mengisi EXPENSE ACCOUNT NO di Template Pelunasan. Sama seperti menu
# Payment Piutang ISMA.
# ---------------------------------------------------------------------------
BANK_ACCOUNT_TABLE = [
    ("BSI TAUD - 1330000038", "11013"),
    ("BSI TKIT 1 - 7364769932", "11030"),
    ("BSI TK 2 - 1330000089", "11017"),
    ("BSI SDIT - 7364770175", "11029"),
    ("BSI TABUNGAN SDIT - 7364770396", "11036"),
    ("BSI - 483 - 7193011483", "11001"),
    ("BSI - 8964252740", "11011"),
    ("BSI KC - 7341714472", "11005"),
    ("BSI LTQ 1 - 7180990156", "11018"),
    ("BJB SDIT - 5210206036346", "11009"),
]
BANK_ACCOUNT_MAP = {normalize(nama): akun for nama, akun in BANK_ACCOUNT_TABLE}

CASH_ACCOUNT_TABLE = [
    ("TD01", "100020305"),
    ("TK01", "100020306"),
    ("TK02", "100020307"),
    ("SD01", "100020303"),
    ("SPQ1", "100020304"),
    ("KC01", "100020302"),
]
CASH_ACCOUNT_MAP = {normalize(dept): akun for dept, akun in CASH_ACCOUNT_TABLE}


def get_expense_account(metode: str, akun_bank: str, dept: str):
    """Tentukan No Akun untuk EXPENSE ACCOUNT NO di Template Pelunasan."""
    if metode == "transfer":
        return BANK_ACCOUNT_MAP.get(normalize(akun_bank)) if akun_bank else None
    else:
        return CASH_ACCOUNT_MAP.get(normalize(dept))


def parse_bulan_mm_yyyy(s):
    """
    Parse kolom Bulan format 'MM-YYYY' (misal '08-2026') -> (year, month).
    Mengembalikan (None, None) kalau tidak bisa diparse.
    """
    if pd.isna(s) or not s:
        return None, None
    parts = str(s).strip().split("-")
    if len(parts) == 2:
        try:
            return int(parts[1]), int(parts[0])  # year, month
        except ValueError:
            pass
    return None, None


# =============================================================================
# Master data ISMA
# =============================================================================

ISMA_CUSTOMERS = [
    {"id": "Siswa-KC01", "nama": "Siswa-KC01", "dept": "KC01", "cabang": "Kantor Pusat"},
    {"id": "Siswa-SD01", "nama": "Siswa-SD01", "dept": "SD01", "cabang": "Kantor Pusat"},
    {"id": "Siswa-SPQ1", "nama": "Siswa-SPQ1", "dept": "SPQ1", "cabang": "Kantor Pusat"},
    {"id": "Siswa-TD01", "nama": "Siswa-TD01", "dept": "TD01", "cabang": "Kantor Pusat"},
    {"id": "Siswa-TK01", "nama": "Siswa-TK01", "dept": "TK01", "cabang": "Kantor Pusat"},
    {"id": "Siswa-TK02", "nama": "Siswa-TK02", "dept": "TK02", "cabang": "Kantor Pusat"},
]

# (Departemen, Nama Produk ISMA) -> Kode Barang di Accurate
# Catatan: hanya entry "SPP" per departemen yang sekarang benar-benar
# dipakai; entry lain tetap disimpan sebagai referensi tapi tidak diproses.
ISMA_PRODUCT_MAP = {
    ("TD01", "IP"): "TD01.IP-2026",
    ("TD01", "DKS"): "TD01.DKS-26Sem1",
    ("TD01", "PKBM"): "TD01.PKBM-2026",
    ("TD01", "SPP"): "TD01.SPP-2607",
    ("TD01", "Buku"): "TD01.BK-2026",
    ("TD01", "MRTL"): "TD01.MRTL-2026",
    ("TD01", "DU"): "TD01.DU-2026",
    ("TD01", "DB"): "TD01.DB-2026",
    ("TK01", "IP"): "TK01.IP-2026",
    ("TK01", "DKS"): "TK01.DKS-26Sem1",
    ("TK01", "PKBM"): "TK01.PKBM-2026",
    ("TK01", "SPP"): "TK01.SPP-2607",
    ("TK01", "Buku"): "TK01.BK-2026",
    ("TK01", "DU"): "TK01.DU-2026",
    ("TK01", "DB"): "TK01.DB-2026",
    ("TK02", "IP"): "TK02.IP-2026",
    ("TK02", "DKS"): "TK02.DKS-26Sem1",
    ("TK02", "PKBM"): "TK02.PKBM-2026",
    ("TK02", "SPP"): "TK02.SPP-2607",
    ("TK02", "Buku"): "TK02.BK-2026",
    ("TK02", "DU"): "TK02.DU-2026",
    ("TK02", "DB"): "TK02.DB-2026",
    ("SD01", "IP"): "SD01.IP-2026",
    ("SD01", "DKS"): "SD01.DKS-2026",
    ("SD01", "PKBM"): "SD01.PKBM-2026",
    ("SD01", "SPP"): "SD01.SPP-2607",
    ("SD01", "Buku"): "SD01.BK-2026",
    ("SD01", "DU"): "SD01.DU-2026",
    ("SD01", "DB"): "SD01.DB-2026",
    ("SPQ1", "IP"): "SPQ1.IP-2026",
    ("SPQ1", "SPP"): "SPQ1.SPP-2607",
    ("SPQ1", "DKS"): "SPQ1.DKS-2026",
    ("SPQ1", "PPS"): "SPQ1.PELATIHAN-2026",
    ("SPQ1", "SPA"): "SPQ1.SEWA-2026",
    ("SPQ1", "Buku"): "SPQ1.BK-2026",
    ("SPQ1", "LKS"): "SPQ1.LKS-2026",
    ("SPQ1", "Kesehatan"): "SPQ1.KES-2026",
    ("SPQ1", "IPM"): "SPQ1.IP-2026",
    ("SPQ1", "PF"): "SPQ1.PERFAS-2026",
    ("SPQ1", "DB"): "SPQ1.DB-2026",
    ("SPQ1", "SRGM"): "SPQ1.SRGM-2026",
    ("KC01", "Buku"): "KC01.BK-2026",
    ("KC01", "DKS"): "KC01.DKS-2026",
    ("KC01", "IP"): "KC01.IP-2026",
    ("KC01", "SPP"): "KC01.SPP-2607",
    ("KC01", "DB"): "KC01.DB-2026",
}

# Kolom produk yang diproses menu ini. CATATAN REVISI: sekarang HANYA "SPP"
# yang diproses -- Buku/PKBM/DKS/IP/DB/MRTL/DU dikeluarkan sepenuhnya,
# tidak akan pernah muncul di sheet Template maupun sheet Unregister.
ISMA_PRODUCT_COLS = ["SPP"]


def parse_id_tanggal(s):
    """Parse tanggal (DD-MM-YYYY / tanggal Excel) jadi Timestamp, atau None."""
    return parse_tanggal(s)


def render_isma_menu():
    st.title("📚 Konversi Laporan Pembayaran ISMA (SPP)")
    st.caption(
        "Upload laporan pembayaran (Excel) untuk 1 departemen/unit, "
        "lalu unduh file siap-import ke Accurate. "
        "Catatan: menu ini HANYA memproses produk SPP — produk lain "
        "(Buku, PKBM, DKS, IP, DB, dll) tidak diproses sama sekali.\n\n"
        "Aturan baru (sesuai aturan_template ISMA): untuk transaksi "
        "TRANSFER, bulan tanggal transaksi (kolom Tgl) harus sama dengan "
        "bulan tanggal transfer (kolom Tgl Transfer). Jika bulannya "
        "berbeda, baris tersebut TIDAK dibuatkan template melainkan "
        "dimasukkan ke file notifikasi. Untuk transfer yang diproses, "
        "tanggal yang dipakai adalah tanggal transfer (kolom Tgl Transfer)."
    )

    st.header("1. Pilih Customer (Unit/Departemen)")
    nama_list = [c["nama"] for c in ISMA_CUSTOMERS]
    selected_nama = st.selectbox("Nama Pelanggan", nama_list, key="isma_customer")
    selected_customer = next(c for c in ISMA_CUSTOMERS if c["nama"] == selected_nama)
    customer_no = selected_customer["id"]
    dept = selected_customer["dept"]
    cabang = selected_customer["cabang"]

    col1, col2, col3 = st.columns(3)
    col1.metric("Customer No", customer_no)
    col2.metric("Departemen", dept)
    col3.metric("Cabang", cabang)

    st.header("2. Upload File Laporan Pembayaran (.xlsx)")
    uploaded = st.file_uploader(
        "Pilih file Excel laporan pembayaran (format baru seperti SDIT.xlsx juga bisa)",
        type=["xlsx", "xls"], key="isma_upload",
    )

    if uploaded is None:
        st.info("Silakan upload file laporan pembayaran (.xlsx) untuk melanjutkan.")
        return

    try:
        # Format baru (contoh SDIT.xlsx): ada kolom Angkatan & Kelas, blok
        # ringkasan di bawah data, dan kolom catatan tanpa header di kanan
        # kolom Total. Parser membuang ringkasan/catatan itu dan melengkapi
        # baris lanjutan (Bulan + SPP berikutnya) dari header transaksinya.
        data, meta = parse_laporan_pembayaran(uploaded)
    except ValueError as e:
        st.error(str(e))
        st.stop()

    info = " • ".join(
        f"{k}: {meta[k]}" for k in ("Sekolah", "Tanggal") if meta.get(k)
    )
    if meta.get("_jumlah_transaksi"):
        info = (info + " • " if info else "") + f"{meta['_jumlah_transaksi']} transaksi"
    if info:
        st.info(info)
    if (meta.get("_total_pembayaran") is not None
            and abs(meta["_total_pembayaran"] - meta.get("_total_produk", 0)) > 0.5):
        st.warning(
            "Total kolom Total tidak sama dengan jumlah nominal produk "
            f"(Rp{meta['_total_pembayaran']:,.0f} vs Rp{meta['_total_produk']:,.0f}) "
            "— cek lagi file-nya sebelum import ke Accurate."
        )

    st.write("Preview data transaksi (blok ringkasan di bawah data sudah dibuang):")
    st.dataframe(data.head(20), use_container_width=True)

    col_no = find_column(data, ["No"])
    col_noref = find_column(data, ["No Ref"])
    col_tgl = find_column(data, ["Tgl"])
    col_periode = find_column(data, ["Periode"])
    col_bulan = find_column(data, ["Bulan"])
    col_metode = find_column(data, ["Metode"])
    col_tgltransfer = find_column(data, ["Tgl Transfer"])
    col_siswa = find_column(data, ["Siswa"])
    col_nis = find_column(data, ["NIS"])
    col_bank = find_column(data, ["Akun Bank", "Bank"])

    col_spp = find_column(data, ["SPP"])
    if col_spp is None:
        st.error("Kolom 'SPP' tidak ditemukan di file input. Menu ini hanya memproses produk SPP.")
        st.stop()
    product_col_map = {"SPP": col_spp}

    # Sekarang wajib: No, Tgl, Bulan, Periode, Metode. SPP difilter oleh
    # Bulan DAN Periode sekaligus (baris harus cocok keduanya).
    required_missing = [
        name for name, col in [
            ("No", col_no), ("Tgl", col_tgl), ("Bulan", col_bulan),
            ("Periode", col_periode), ("Metode", col_metode),
        ] if col is None
    ]
    if required_missing:
        st.error("Kolom berikut tidak ditemukan di file input: " + ", ".join(required_missing))
        st.stop()

    # ambil daftar Bulan & Periode unik dari file untuk dropdown filter
    # Urut kronologis (bukan abjad: "01-2027" harus sesudah "12-2026").
    bulan_options = sorted(
        {str(v).strip() for v in data[col_bulan].dropna().tolist() if str(v).strip()},
        key=lambda v: parse_bulan(v) or pd.Timestamp.max,
    )
    periode_options = sorted({str(v).strip() for v in data[col_periode].dropna().tolist() if str(v).strip()})

    if not bulan_options or not periode_options:
        st.error("Tidak ditemukan nilai Bulan atau Periode di file ini.")
        st.stop()

    st.header("3. Pilih Bulan & Periode Tagihan")
    st.caption("Bulan Tagihan dan Periode Tagihan dipakai bersamaan untuk memfilter baris SPP yang diproses (baris harus cocok keduanya).")
    fc1, fc2 = st.columns(2)
    selected_bulan = fc1.selectbox("Bulan Tagihan (untuk SPP)", bulan_options, key="isma_bulan")
    selected_periode = fc2.selectbox("Periode Tagihan (untuk SPP)", periode_options, key="isma_periode")

    # Hitung nomor piutang SPP (PAYMENT NUMBER) dari Bulan yang dipilih.
    # Format: {dept}.SPP-{YYMM}, contoh "SD01.SPP-2608" untuk Bulan "08-2026".
    bulan_year, bulan_month = parse_bulan_mm_yyyy(selected_bulan)
    if bulan_year and bulan_month:
        spp_piutang_number = f"{dept}.SPP-{bulan_year % 100:02d}{bulan_month:02d}"
    else:
        spp_piutang_number = ISMA_PRODUCT_MAP.get((dept, "SPP"), "")

    # ----- melt: pecah kolom SPP jadi baris transaksi tersendiri -----
    #
    # ATURAN BARU (sesuai aturan_template ISMA):
    #   - Untuk TRANSFER: bulan tanggal transaksi (kolom Tgl / C) harus SAMA
    #     dengan bulan tanggal transfer (kolom Tgl Transfer / R). Jika berbeda,
    #     baris masuk ke file notifikasi (tidak dibuatkan template).
    #     Jika sama, tanggal yang dipakai = tanggal transfer (kolom R).
    #   - Untuk CASH: selalu diproses, tanggal dari kolom Tgl (C).
    records = []
    notification_records = []
    for _, r in data.iterrows():
        metode_raw = str(r[col_metode]).strip().lower() if pd.notna(r[col_metode]) else ""
        if metode_raw not in ("cash", "transfer"):
            continue
        for prod, col in product_col_map.items():
            val = r[col]
            if pd.isna(val) or val == 0:
                continue

            bulan_val = str(r[col_bulan]).strip() if pd.notna(r[col_bulan]) else None
            if bulan_val != selected_bulan:
                continue
            periode_val = str(r[col_periode]).strip() if pd.notna(r[col_periode]) else None
            if periode_val != selected_periode:
                continue

            # Tanggal transaksi (kolom C) — selalu di-parse untuk acuan.
            tgl = parse_id_tanggal(r[col_tgl])
            if tgl is None:
                continue

            siswa_val = str(r[col_siswa]).strip() if col_siswa is not None and pd.notna(r[col_siswa]) else ""
            nis_val = str(r[col_nis]).strip() if col_nis is not None and pd.notna(r[col_nis]) else ""
            noref_val = str(r[col_noref]).strip() if col_noref is not None and pd.notna(r[col_noref]) else ""
            bank_val = str(r[col_bank]).strip() if col_bank is not None and pd.notna(r[col_bank]) else ""

            # ---- Logika matching bulan + tanggal efektif ----
            if metode_raw == "transfer":
                tgltransfer_dt = (
                    parse_id_tanggal(r[col_tgltransfer])
                    if col_tgltransfer is not None else None
                )
                if tgltransfer_dt is not None:
                    tgltransfer_str = tgltransfer_dt.strftime("%d-%m-%Y")
                    # Cek kecocokan bulan antara Tgl (C) dan Tgl Transfer (R).
                    # Jika bulan & tahun berbeda -> notifikasi, tidak dibuatkan
                    # template.
                    if (tgl.month != tgltransfer_dt.month
                            or tgl.year != tgltransfer_dt.year):
                        notification_records.append({
                            "Tgl Transaksi (C)": tgl.strftime("%d-%m-%Y"),
                            "Tgl Transfer (R)": tgltransfer_str,
                            "Bulan Transaksi": tgl.strftime("%m-%Y"),
                            "Bulan Transfer": tgltransfer_dt.strftime("%m-%Y"),
                            "Siswa": siswa_val,
                            "NIS": nis_val,
                            "No Ref": noref_val,
                            "Metode": metode_raw,
                            "Akun Bank": bank_val,
                            "Produk": prod,
                            "Nominal": float(val),
                            "Bulan Tagihan": bulan_val,
                            "Periode": periode_val,
                            "Alasan": (
                                f"Bulan transaksi ({tgl.strftime('%m-%Y')}) "
                                f"berbeda dari bulan transfer "
                                f"({tgltransfer_dt.strftime('%m-%Y')}) — "
                                "tidak dibuatkan template"
                            ),
                        })
                        continue
                    # Bulan cocok -> tanggal efektif = tanggal transfer (R).
                    effective_tgl = tgltransfer_dt
                else:
                    # Transfer tapi Tgl Transfer kosong -> pakai Tgl (C).
                    effective_tgl = tgl
                    tgltransfer_str = ""
            else:
                # Cash -> tanggal efektif = Tgl (C).
                effective_tgl = tgl
                tgltransfer_str = ""

            records.append({
                "Produk": prod,
                "Nominal": float(val),
                "Metode": metode_raw,
                "Tanggal": effective_tgl,
                "Siswa": siswa_val,
                "NIS": nis_val,
                "NoRef": noref_val,
                "Bank": bank_val,
                "TglTransfer": tgltransfer_str,
            })

    # Tampilkan ringkasan baris yang masuk notifikasi (beda bulan).
    if notification_records:
        notif_df = pd.DataFrame(notification_records)
        st.warning(
            f"Ada **{len(notification_records)}** baris TRANSFER yang tidak "
            f"dibuatkan template karena bulan transaksi (kolom Tgl) berbeda "
            f"dari bulan transfer (kolom Tgl Transfer). Baris-baris ini "
            f"tersedia di file notifikasi yang bisa diunduh di bawah."
        )
        with st.expander("Lihat daftar baris yang tidak diproses (notifikasi)"):
            st.dataframe(notif_df, use_container_width=True, hide_index=True)

    if not records:
        st.warning(
            "Tidak ada transaksi SPP yang cocok dengan Bulan & Periode yang dipilih"
            " (setelah memfilter baris transfer yang bulannya berbeda). "
            "Coba pilih Bulan atau Periode lain."
        )
        return

    trans_df = pd.DataFrame(records)

    # produk yang tidak ada di mapping departemen ini -> unregister
    # (untuk SPP normalnya selalu ada di ISMA_PRODUCT_MAP, tapi tetap dicek
    # untuk jaga-jaga kalau departemen tertentu belum didaftarkan SPP-nya)
    unmapped_products = sorted({
        p for p in trans_df["Produk"].unique()
        if (dept, p) not in ISMA_PRODUCT_MAP
    })
    if unmapped_products:
        st.warning(
            f"Produk berikut tidak ada di daftar mapping kode barang untuk departemen {dept}, "
            "akan masuk ke daftar Unregister: " + ", ".join(unmapped_products)
        )

    mapped_df = trans_df[~trans_df["Produk"].isin(unmapped_products)].copy()
    unmapped_df = trans_df[trans_df["Produk"].isin(unmapped_products)].copy()

    # ----- Cash: total per (tanggal, produk); Siswa/NIS/TglTransfer hilang
    #       karena digabung.
    # ----- Transfer: apa adanya (tidak digabung), Siswa/NIS/TglTransfer
    #       dipertahankan.
    cash_df = mapped_df[mapped_df["Metode"] == "cash"]
    transfer_df = mapped_df[mapped_df["Metode"] == "transfer"]

    cash_grouped = cash_df.groupby(["Tanggal", "Produk"], as_index=False).agg(Nominal=("Nominal", "sum"))
    cash_grouped["Metode"] = "cash"
    cash_grouped["Siswa"] = ""
    cash_grouped["NIS"] = ""
    cash_grouped["NoRef"] = ""
    cash_grouped["Bank"] = ""
    cash_grouped["TglTransfer"] = ""

    final_lines = pd.concat(
        [
            cash_grouped,
            transfer_df[["Tanggal", "Produk", "Nominal", "Metode", "Siswa", "NIS", "NoRef", "Bank", "TglTransfer"]],
        ],
        ignore_index=True,
    )
    final_lines = final_lines.sort_values(["Tanggal", "Produk"])

    st.header("4. Hasil Konversi")

    # =======================================================================
    # A. Template Faktur Penjualan (TEMPLATE_HEADERS)
    # =======================================================================
    output_rows = []
    for (tanggal, produk), sub in final_lines.groupby(["Tanggal", "Produk"]):
        mmYY = tanggal.strftime("%m%y")
        dd = tanggal.strftime("%d")
        # ITEM:ITEM NO untuk SPP diambil dari spp_piutang_number (dinamis
        # sesuai bulan yang dipilih, misal SD01.SPP-2609 untuk September).
        # Bukan dari ISMA_PRODUCT_MAP yang hardcode bulan awal tahun ajaran.
        kode_barang = spp_piutang_number if produk == "SPP" else ISMA_PRODUCT_MAP.get((dept, produk))
        # Tanggal ditulis persis format tanggal di file inputan (dd-mm-yyyy).
        date_str = tanggal.strftime("%d-%m-%Y")

        for line_no, (_, r) in enumerate(sub.iterrows(), start=1):
            row = empty_row()
            # Metode (CASH/TRANSFER) diambil per baris dari kolom "Metode",
            # disisipkan ke NUMBER. Diambil per baris (bukan per grup) karena
            # 1 grup (tanggal+produk) bisa berisi campuran cash & transfer.
            metode_label = r["Metode"].upper()
            base_number = f"ISMA-{metode_label}-{produk}-{dept}-{mmYY}-{dd}"
            # NUMBER dikasih suffix .1, .2, dst supaya unik per baris.
            number_val = f"{base_number}.{line_no}"
            row["CUSTOMER NO"] = customer_no
            row["NUMBER"] = number_val
            row["BRANCH"] = cabang
            row["DATE"] = date_str
            row["ITEM:ITEM NO"] = kode_barang
            row["ITEM:QUANTITY"] = 1
            row["ITEM:UNITPRICE"] = r["Nominal"]
            row["ITEM:DEPT NAME"] = dept

            # ITEM:ITEM NOTES: kalau transfer -> nama bank & tanggal transfer;
            # kalau cash -> cukup "Cash".
            if r["Metode"] == "transfer":
                notes_parts = []
                if r["Bank"]:
                    notes_parts.append(f"Bank: {r['Bank']}")
                if r["TglTransfer"]:
                    notes_parts.append(f"Tanggal Transfer: {r['TglTransfer']}")
                row["ITEM:ITEM NOTES"] = "; ".join(notes_parts) if notes_parts else "Transfer"
            else:
                row["ITEM:ITEM NOTES"] = "Cash"

            # DESCRIPTION: format "{Nama Siswa}_{No Ref}", hanya untuk transfer
            # (cash sudah digabung lintas siswa jadi tidak ada siswa/no ref
            # tunggal yang bisa dipakai).
            if r["Metode"] == "transfer" and (r["Siswa"] or r["NoRef"]):
                row["DESCRIPTION"] = f"{r['Siswa']}_{r['NoRef']}"

            output_rows.append(row)

    out_df = pd.DataFrame(output_rows, columns=TEMPLATE_HEADERS)
    st.subheader("A. Template Faktur Penjualan")
    st.dataframe(out_df, use_container_width=True)

    # =======================================================================
    # B. Template Pelunasan (PAYMENT_HEADERS)
    # =======================================================================
    payment_rows = []
    unmatched_account_rows = []
    for (tanggal, produk), sub in final_lines.groupby(["Tanggal", "Produk"]):
        mmYY = tanggal.strftime("%m%y")
        dd = tanggal.strftime("%d")
        date_str = tanggal.strftime("%d-%m-%Y")

        for line_no, (_, r) in enumerate(sub.iterrows(), start=1):
            metode_label = r["Metode"].upper()
            expense_account = get_expense_account(r["Metode"], r["Bank"], dept)

            prow = {h: None for h in PAYMENT_HEADERS}
            prow["CUSTOMER NO"] = customer_no
            prow["NUMBER"] = f"ISMA-{metode_label}-{produk}-{dept}-{mmYY}-{dd}.{line_no}_P"
            prow["BRANCH"] = cabang
            prow["DATE"] = date_str
            prow["EXPENSE ACCOUNT NO"] = expense_account
            prow["PAYMENT TOTAL"] = r["Nominal"]
            prow["PAYMENT NUMBER"] = spp_piutang_number
            prow["PAYMENT VALUE"] = r["Nominal"]
            prow["PAYING BANK"] = "Transfer Bank" if r["Metode"] == "transfer" else "Cash"

            # DESCRIPTION: transfer -> "{siswa}_{NIS}"; cash -> nomor piutang.
            if r["Metode"] == "transfer":
                if r["Siswa"] or r["NIS"]:
                    prow["DESCRIPTION"] = f"{r['Siswa']}_{r['NIS']}"
                else:
                    prow["DESCRIPTION"] = "Transfer"
            else:
                prow["DESCRIPTION"] = spp_piutang_number

            payment_rows.append(prow)

            if expense_account is None:
                unmatched_account_rows.append({
                    "NUMBER": prow["NUMBER"],
                    "PAYING BANK": prow["PAYING BANK"],
                    "Dicari dari": r["Bank"] if r["Metode"] == "transfer" else f"CASH - {dept}",
                    "Catatan": "Bank/Departemen tidak ditemukan di tabel konversi No Akun",
                })

    payment_df = pd.DataFrame(payment_rows, columns=PAYMENT_HEADERS)

    if unmatched_account_rows:
        st.warning(
            f"Ada {len(unmatched_account_rows)} baris di Template Pelunasan yang "
            "EXPENSE ACCOUNT NO-nya dikosongkan karena bank/departemen tidak "
            "ditemukan di tabel konversi No Akun."
        )
        with st.expander("Lihat baris yang No Akun-nya tidak ketemu"):
            st.dataframe(pd.DataFrame(unmatched_account_rows), use_container_width=True, hide_index=True)

    st.subheader("B. Template Pelunasan")
    st.dataframe(payment_df.fillna(""), use_container_width=True)

    # =======================================================================
    # C. Unregister (produk tidak ada di mapping)
    # =======================================================================
    unmapped_df = unmapped_df.rename(columns={"Nominal": "Nominal (belum ditotal)"})
    unmapped_df["Departemen"] = dept

    # =======================================================================
    # Download buttons
    # =======================================================================
    buf_faktur = to_excel_bytes(out_df, "Template")
    buf_pelunasan = to_excel_bytes(payment_df, "Pelunasan")
    buf_unreg = to_excel_bytes(unmapped_df, "Unregister")

    st.header("5. Download")
    dl1, dl2 = st.columns(2)
    with dl1:
        st.download_button(
            "⬇️ Download Template Faktur Penjualan (.xlsx)",
            data=buf_faktur,
            file_name=f"Template_Accurate_ISMA_{dept}_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with dl2:
        st.download_button(
            "⬇️ Download Template Pelunasan (.xlsx)",
            data=buf_pelunasan,
            file_name=f"Template_Pelunasan_ISMA_{dept}_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    # File notifikasi (baris transfer yang bulan transaksi != bulan transfer)
    if notification_records:
        notif_df = pd.DataFrame(notification_records)
        buf_notif = to_excel_bytes(notif_df, "Notifikasi")
        st.download_button(
            "⬇️ Download File Notifikasi — Beda Bulan (.xlsx)",
            data=buf_notif,
            file_name=f"Notifikasi_ISMA_{dept}_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    # Unregister
    if not unmapped_df.empty:
        st.download_button(
            "⬇️ Download Daftar Unregister (.xlsx)",
            data=buf_unreg,
            file_name=f"Unregister_ISMA_{dept}_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.success("Semua produk sudah terdaftar di mapping, tidak ada yang perlu dicek.")
