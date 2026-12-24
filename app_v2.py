cat << 'EOF' > ~/Documents/app_v2.py
import io
import traceback
import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Simple Doc v2 (2-Step)", page_icon="🗂️", layout="wide")
st.title("🗂️ Simple Doc Automation v2")
st.caption("Alur terpisah: (1) Penggabungan file saja, lalu (2) Proses merge & ketentuan berlaku.")

# ==========================================
# SIDEBAR: MASTERDATA & TEMPLATE
# ==========================================
with st.sidebar:
    st.header("⚙️ Masterdata Ensiklopedia SKU")
    master_file = st.file_uploader(
        "Upload Ensiklopedia SKU (.xlsx / .csv) — wajib untuk Tahap 2",
        type=["xlsx", "csv"],
        key="master_v2"
    )
    st.divider()
    st.header("📄 Template (Opsional)")
    template_file = st.file_uploader(
        "Upload Template (.xlsx)",
        type=["xlsx"],
        key="tpl_v2"
    )

# ==========================================
# MAIN: PILIH TAHAP PROSES
# ==========================================
tab1, tab2 = st.tabs([
    "1️⃣ Tahap 1: Penggabungan Saja",
    "2️⃣ Tahap 2: Merge & Ketentuan Berlaku"
])

# ------------------------------------------
# TAHAP 1: PENGGABUNGAN SAJA
# ------------------------------------------
with tab1:
    st.subheader("1️⃣ Penggabungan Beberapa File Container")
    st.write("Menyatukan semua sheet dari beberapa file `.xlsx` ke dalam 1 file gabungan mentah tanpa mengubah aturan/format lanjutan.")

    container_files = st.file_uploader(
        "Upload file container (.xlsx)",
        type=["xlsx"],
        accept_multiple_files=True,
        key="containers_v2"
    )
    out_name_1 = st.text_input("Nama File Output Tahap 1 (tanpa .xlsx)", value="GABUNGAN_MENTAH", key="out1")

    if st.button("🚀 Jalankan Penggabungan Saja", type="primary", use_container_width=True):
        if not container_files:
            st.warning("Upload minimal 1 file container (.xlsx) terlebih dahulu.")
        else:
            try:
                with st.spinner("Menggabungkan file container..."):
                    wb_merged = openpyxl.Workbook()
                    default_ws = wb_merged.active
                    total_sheets = 0

                    for f in container_files:
                        wb_src = openpyxl.load_workbook(io.BytesIO(f.getvalue()), data_only=False)
                        short_src = f.name.replace(".xlsx", "")[:14]

                        for s_name in wb_src.sheetnames:
                            ws_src = wb_src[s_name]
                            new_title = f"{short_src}_{s_name}"[:31]
                            ws_dst = wb_merged.create_sheet(title=new_title)

                            for row in ws_src.iter_rows(values_only=True):
                                ws_dst.append(row)

                            total_sheets += 1

                    if total_sheets > 0:
                        wb_merged.remove(default_ws)

                    out_buf = io.BytesIO()
                    wb_merged.save(out_buf)
                    out_buf.seek(0)

                    # Simpan ke session_state agar langsung bisa dipakai di Tahap 2
                    st.session_state["hasil_gabung_bytes"] = out_buf.getvalue()
                    st.session_state["hasil_gabung_name"] = f"{out_name_1}.xlsx"

                st.success(f"✅ Selesai! {len(container_files)} file ({total_sheets} sheet) berhasil digabungkan.")
                st.download_button(
                    label=f"⬇️ Download {out_name_1}.xlsx",
                    data=out_buf.getvalue(),
                    file_name=f"{out_name_1}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
            except Exception as e:
                st.error(f"Terjadi kesalahan saat penggabungan: {e}")
                st.code(traceback.format_exc())

# ------------------------------------------
# TAHAP 2: MERGE & KETENTUAN BERLAKU
# ------------------------------------------
with tab2:
    st.subheader("2️⃣ Proses Merge & Ketentuan Berlaku")
    st.write("Ambil hasil dari **Tahap 1** (otomatis tersimpan) atau upload file gabungan secara manual, lalu terapkan aturan merge, BM/PPH, dan formatting.")

    sumber_t2 = st.radio(
        "Sumber File Gabungan:",
        ["Gunakan hasil Tahap 1 (otomatis)", "Upload file gabungan manual (.xlsx)"],
        horizontal=True
    )

    gabung_bytes = None
    gabung_label = None

    if sumber_t2 == "Gunakan hasil Tahap 1 (otomatis)":
        if "hasil_gabung_bytes" in st.session_state:
            gabung_bytes = st.session_state["hasil_gabung_bytes"]
            gabung_label = st.session_state["hasil_gabung_name"]
            st.info(f"File siap diproses: **{gabung_label}**")
        else:
            st.warning("Belum ada hasil dari Tahap 1. Jalankan Tahap 1 dulu atau pilih upload manual.")
    else:
        up_gabung = st.file_uploader("Upload file gabungan (.xlsx)", type=["xlsx"], key="up_gabung_t2")
        if up_gabung:
            gabung_bytes = up_gabung.getvalue()
            gabung_label = up_gabung.name

    out_name_2 = st.text_input("Nama File Output Akhir (tanpa .xlsx)", value="SIMPLE_DOC_V2_FINAL", key="out2")

    if st.button("✨ Jalankan Merge & Ketentuan Berlaku", type="primary", use_container_width=True):
        if not gabung_bytes:
            st.warning("File gabungan belum tersedia.")
        elif not master_file:
            st.error("Upload file Masterdata Ensiklopedia SKU di sidebar kiri terlebih dahulu.")
        else:
            try:
                with st.spinner("Memproses merge & ketentuan berlaku..."):
                    # TODO: Pasang aturan merge, BM/PPH, gambar, dan ketentuan khusus di sini
                    wb_final = openpyxl.load_workbook(io.BytesIO(gabung_bytes), data_only=False)

                    out_final = io.BytesIO()
                    wb_final.save(out_final)
                    out_final.seek(0)

                st.success("✅ Tahap 2 selesai!")
                st.download_button(
                    label=f"⬇️ Download {out_name_2}.xlsx",
                    data=out_final.getvalue(),
                    file_name=f"{out_name_2}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
            except Exception as e:
                st.error(f"Terjadi kesalahan pada Tahap 2: {e}")
                st.code(traceback.format_exc())
EOF
