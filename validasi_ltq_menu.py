"""Menu Validasi LTQ: cek laporan Accurate vs laporan PDF."""

import io
from datetime import datetime

import pandas as pd
import streamlit as st

from laporan_ltq import parse_laporan_ltq_pdf
from validasi_ltq import bandingkan, load_conversion_tables, normalisasi_accurate, normalisasi_pdf


def _rp(nilai):
    return f"Rp{nilai:,.0f}".replace(",", ".")


def render_validasi_ltq_menu():
    st.title("✅ Validasi LTQ — Accurate vs Laporan PDF")
    st.caption(
        "Upload laporan PDF fasilitas belajar dan file ekspor faktur "
        "penjualan dari Accurate, lalu menu ini membandingkan qty dan "
        "nilai per tanggal serta per barang. Nama barang diseragamkan "
        "dengan master LTQ, jadi BUKU MENULIS HIJAIYYAH di PDF dianggap "
        "sama dengan BUKU HIJAIYAH (100045) di Accurate."
    )

    tables = load_conversion_tables()
    area = st.selectbox("Cabang LTQ", list(tables.keys()))

    col1, col2 = st.columns(2)
    with col1:
        pdf_file = st.file_uploader(
            "1. Laporan PDF fasilitas belajar", type=["pdf"], key="validasi_pdf")
    with col2:
        acc_file = st.file_uploader(
            "2. Ekspor faktur penjualan Accurate (.xlsx / .csv)",
            type=["xlsx", "xls", "csv"], key="validasi_accurate",
            help="Ekspor dari Accurate yang berisi tanggal faktur, nama/kode "
                 "barang, kuantitas, dan total harga. File template hasil "
                 "konversi menu LTQ juga bisa dipakai untuk cek sebelum import.",
        )

    if not pdf_file or not acc_file:
        st.info("Upload kedua file untuk memulai validasi.")
        return

    try:
        df_pdf_raw, meta = parse_laporan_ltq_pdf(pdf_file)
    except ValueError as e:
        st.error(str(e))
        return
    try:
        acc, info = normalisasi_accurate(acc_file.getvalue(), acc_file.name, area, tables)
    except ValueError as e:
        st.error(str(e))
        return
    pdf = normalisasi_pdf(df_pdf_raw, area, tables)
    hasil = bandingkan(pdf, acc)
    r = hasil["ringkasan"]

    st.caption(
        f"File Accurate terbaca dari sheet **{info['sheet']}**, header baris "
        f"{info['baris_header']}, kolom terdeteksi: "
        + ", ".join(f"{k} = {v}" for k, v in info["kolom"].items())
    )

    if r["cocok"] and hasil["detail_selisih"].empty:
        st.success(
            f"🎉 Cocok semua. Total PDF {_rp(r['nilai_pdf'])} "
            f"({r['qty_pdf']:,.0f} pcs, {r['baris_pdf']} baris) sama dengan "
            f"Accurate {_rp(r['nilai_accurate'])} "
            f"({r['qty_accurate']:,.0f} pcs, {r['baris_accurate']} baris), "
            "termasuk rincian per tanggal dan per barang."
        )
    else:
        st.warning(
            f"Ada selisih. PDF: {_rp(r['nilai_pdf'])} ({r['qty_pdf']:,.0f} pcs, "
            f"{r['baris_pdf']} baris) — Accurate: {_rp(r['nilai_accurate'])} "
            f"({r['qty_accurate']:,.0f} pcs, {r['baris_accurate']} baris). "
            f"Selisih nilai {_rp(r['selisih_nilai'])}, selisih qty "
            f"{r['selisih_qty']:,.0f} pcs. Lihat rincian di bawah."
        )

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total PDF", _rp(r["nilai_pdf"]))
    c2.metric("Total Accurate", _rp(r["nilai_accurate"]),
              delta=_rp(r["selisih_nilai"]) if r["selisih_nilai"] else None)
    c3.metric("Qty PDF", f"{r['qty_pdf']:,.0f}")
    c4.metric("Qty Accurate", f"{r['qty_accurate']:,.0f}",
              delta=f"{r['selisih_qty']:,.0f}" if r["selisih_qty"] else None)

    if not hasil["detail_selisih"].empty:
        st.subheader("Selisih per tanggal & barang")
        st.dataframe(hasil["detail_selisih"], use_container_width=True, hide_index=True)

    if not hasil["per_tanggal"].empty:
        st.subheader("Per tanggal")
        tampil = hasil["per_tanggal"].copy()
        tampil["Tanggal"] = pd.to_datetime(tampil["Tanggal"]).dt.strftime("%d-%m-%Y")
        st.dataframe(tampil, use_container_width=True, hide_index=True)

    st.subheader("Per barang")
    st.dataframe(hasil["per_barang"], use_container_width=True, hide_index=True)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        pd.DataFrame([r]).to_excel(writer, index=False, sheet_name="Ringkasan")
        if not hasil["per_tanggal"].empty:
            hasil["per_tanggal"].to_excel(writer, index=False, sheet_name="Per Tanggal")
        hasil["per_barang"].to_excel(writer, index=False, sheet_name="Per Barang")
        hasil["detail_selisih"].to_excel(writer, index=False, sheet_name="Detail Selisih")
    buf.seek(0)
    st.download_button(
        "⬇️ Download hasil validasi (.xlsx)",
        data=buf,
        file_name=f"Validasi_LTQ_{area.replace(' ', '')}_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
