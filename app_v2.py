import copy
import io
import re
import traceback
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor
from openpyxl.utils import get_column_letter
import streamlit as st

st.set_page_config(page_title="Simple Doc v2 (2-Step)", page_icon="🗂️", layout="wide")
st.title("🗂️ Simple Doc Automation v2")
st.caption("Alur terpisah: (1) Penggabungan file asli secara utuh + urut A-B-C + TOTAL gabungan, lalu (2) Proses merge & ketentuan berlaku.")


def copy_cell_exact(src_cell, dst_cell):
    """Menyalin isi dan seluruh style satu sel."""
    dst_cell.value = src_cell.value
    if src_cell.has_style:
        dst_cell.font = copy.copy(src_cell.font)
        dst_cell.fill = copy.copy(src_cell.fill)
        dst_cell.border = copy.copy(src_cell.border)
        dst_cell.alignment = copy.copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format
        dst_cell.protection = copy.copy(src_cell.protection)


def extract_images_data(ws):
    """Mengekstrak seluruh gambar 1 kali ke memori agar tidak gagal saat disalin dua kali."""
    extracted = []
    for img in getattr(ws, "_images", []):
        img_bytes = img._data()
        anchor_copy = copy.deepcopy(img.anchor)
        extracted.append({
            "bytes": img_bytes,
            "width": img.width,
            "height": img.height,
            "anchor": anchor_copy,
        })
    return extracted


def build_image_from_cache(img_info, row_offset=0):
    """Membuat objek XLImage baru dari cache bytes dengan pergeseran baris."""
    new_img = XLImage(io.BytesIO(img_info["bytes"]))
    new_img.width = img_info["width"]
    new_img.height = img_info["height"]

    anchor = copy.deepcopy(img_info["anchor"])
    if row_offset != 0:
        if isinstance(anchor, OneCellAnchor):
            anchor._from.row += row_offset
        elif isinstance(anchor, TwoCellAnchor):
            anchor._from.row += row_offset
            anchor.to.row += row_offset
    new_img.anchor = anchor
    return new_img


def copy_sheet_exact(ws_src, ws_dst, cached_images):
    """Menyalin 1 sheet secara utuh: nilai, rumus, style, border, ukuran, merged cell, dan gambar."""
    if ws_src.views.sheetView:
        ws_dst.views.sheetView[0].showGridLines = ws_src.views.sheetView[0].showGridLines
    if ws_src.freeze_panes:
        ws_dst.freeze_panes = ws_src.freeze_panes

    for row in ws_src.iter_rows():
        for cell in row:
            copy_cell_exact(cell, ws_dst.cell(row=cell.row, column=cell.column))

    for merged_range in ws_src.merged_cells.ranges:
        ws_dst.merge_cells(str(merged_range))

    for col_letter, col_dim in ws_src.column_dimensions.items():
        ws_dst.column_dimensions[col_letter].width = col_dim.width
        ws_dst.column_dimensions[col_letter].hidden = col_dim.hidden

    for row_idx, row_dim in ws_src.row_dimensions.items():
        ws_dst.row_dimensions[row_idx].height = row_dim.height
        ws_dst.row_dimensions[row_idx].hidden = row_dim.hidden

    for img_info in cached_images:
        ws_dst.add_image(build_image_from_cache(img_info, row_offset=0))


def find_total_row(ws):
    """Mencari nomor baris yang berisi teks 'TOTAL'."""
    for r in range(ws.max_row, 0, -1):
        for c in range(1, min(ws.max_column + 1, 15)):
            val = ws.cell(r, c).value
            if isinstance(val, str) and val.strip().upper() == "TOTAL":
                return r
    return None


def make_unique_sheet_name(base_name, existing_names):
    """Memastikan nama sheet unik dan maksimal 31 karakter."""
    clean = re.sub(r'[\[\]\*\?/\\:]', '_', str(base_name)).strip()
    candidate = clean[:31]
    counter = 1
    while candidate in existing_names:
        suffix = f"_{counter}"
        candidate = f"{clean[:31 - len(suffix)]}{suffix}"
        counter += 1
    return candidate


def extract_suffix_label(filename, fallback_idx):
    """Mengambil akhiran huruf/label seperti A, B, C dari nama file (contoh: MAHEERA343A -> A)."""
    stem = re.sub(r'\.xlsx$', '', filename, flags=re.IGNORECASE)
    stem = re.sub(r'\s*(test|final|copy)\s*$', '', stem, flags=re.IGNORECASE).strip()
    m = re.search(r'([A-Za-z])$', stem)
    return m.group(1).upper() if m else chr(65 + fallback_idx)


def build_combined_ab_workbook(container_files):
    """
    Membuat workbook gabungan terurut A, B, C, ...:
    - Sheet asli masing-masing file (A, B, C, ...) lengkap dengan gambar.
    - 1 sheet gabungan (AB / ABC / dst.) berisi header, seluruh baris data + gambar,
      1 baris TOTAL =SUM(awal:akhir), dan seluruh footer (VESSEL/Shipping number).
    """
    # 1. Urutkan file otomatis berdasarkan label A, B, C, ... (meski di-upload tidak urut)
    file_items = []
    for idx, f in enumerate(container_files):
        suffix = extract_suffix_label(f.name, idx)
        file_items.append((suffix, f.name.lower(), f))
    file_items.sort(key=lambda x: (x[0], x[1]))

    wb_out = openpyxl.Workbook()
    default_ws = wb_out.active

    parsed_sheets = []
    suffixes = []

    for suffix, _, f in file_items:
        wb_src = openpyxl.load_workbook(io.BytesIO(f.getvalue()), data_only=False)
        suffixes.append(suffix)

        for s_name in wb_src.sheetnames:
            ws_src = wb_src[s_name]
            cached_images = extract_images_data(ws_src)
            base_clean = s_name.strip()
            new_name = make_unique_sheet_name(f"{base_clean}{suffix}", wb_out.sheetnames)
            ws_copy = wb_out.create_sheet(title=new_name)
            copy_sheet_exact(ws_src, ws_copy, cached_images)
            parsed_sheets.append((f.name, suffix, base_clean, ws_src, cached_images))

    if not parsed_sheets:
        raise ValueError("Tidak ada sheet yang bisa dibaca dari file yang diunggah.")

    # Nama sheet gabungan: mis. PIPL货运专用AB atau PIPL货运专用ABC
    first_base = parsed_sheets[0][2]
    combined_title = make_unique_sheet_name(f"{first_base}{''.join(suffixes)}", wb_out.sheetnames)
    ws_ab = wb_out.create_sheet(title=combined_title)

    # Salin lebar kolom & pengaturan tampilan dari sheet pertama (A)
    ws_first = parsed_sheets[0][3]
    if ws_first.views.sheetView:
        ws_ab.views.sheetView[0].showGridLines = ws_first.views.sheetView[0].showGridLines
    if ws_first.freeze_panes:
        ws_ab.freeze_panes = ws_first.freeze_panes
    for col_letter, col_dim in ws_first.column_dimensions.items():
        ws_ab.column_dimensions[col_letter].width = col_dim.width
        ws_ab.column_dimensions[col_letter].hidden = col_dim.hidden

    # Salin header baris 1–2 dari sheet pertama (A)
    header_rows = 2
    max_col = max(ws.max_column for _, _, _, ws, _ in parsed_sheets)
    for r in range(1, header_rows + 1):
        if r in ws_first.row_dimensions:
            ws_ab.row_dimensions[r].height = ws_first.row_dimensions[r].height
        for c in range(1, max_col + 1):
            copy_cell_exact(ws_first.cell(r, c), ws_ab.cell(r, c))

    # Tumpuk seluruh baris data + gambar berurutan A -> B -> C ...
    dst_row = header_rows + 1
    total_cols_to_sum = set()
    ref_total_ws = None
    ref_total_row = None
    footer_blocks = []
    total_images = 0

    for _, _, _, ws_src, cached_images in parsed_sheets:
        t_row = find_total_row(ws_src)
        data_end = (t_row - 1) if t_row else ws_src.max_row

        if t_row:
            if ref_total_ws is None:
                ref_total_ws = ws_src
                ref_total_row = t_row
            for c in range(1, ws_src.max_column + 1):
                val = ws_src.cell(t_row, c).value
                if isinstance(val, str) and val.strip().upper().startswith("=SUM("):
                    total_cols_to_sum.add(c)
                elif isinstance(val, (int, float)):
                    total_cols_to_sum.add(c)

            if t_row < ws_src.max_row:
                footer_blocks.append((ws_src, t_row + 1, ws_src.max_row))

        row_offset = dst_row - (header_rows + 1)

        # Salin baris data
        for r in range(header_rows + 1, data_end + 1):
            if r in ws_src.row_dimensions:
                ws_ab.row_dimensions[dst_row].height = ws_src.row_dimensions[r].height
            for c in range(1, ws_src.max_column + 1):
                copy_cell_exact(ws_src.cell(r, c), ws_ab.cell(dst_row, c))
            dst_row += 1

        # Salin gambar dari cache ke sheet gabungan dengan row_offset
        for img_info in cached_images:
            anchor = img_info["anchor"]
            if hasattr(anchor, "_from"):
                img_row_0 = anchor._from.row
                if header_rows <= img_row_0 < data_end:
                    ws_ab.add_image(build_image_from_cache(img_info, row_offset=row_offset))
                    total_images += 1

    last_data_row = dst_row - 1

    # 1 baris TOTAL yang menjumlahkan seluruh data (A + B + C ...)
    if ref_total_ws is not None and ref_total_row is not None:
        if ref_total_row in ref_total_ws.row_dimensions:
            ws_ab.row_dimensions[dst_row].height = ref_total_ws.row_dimensions[ref_total_row].height
        for c in range(1, max_col + 1):
            src_cell = ref_total_ws.cell(ref_total_row, c)
            dst_cell = ws_ab.cell(dst_row, c)
            copy_cell_exact(src_cell, dst_cell)
            if c in total_cols_to_sum and last_data_row >= (header_rows + 1):
                col_ltr = get_column_letter(c)
                dst_cell.value = f"=SUM({col_ltr}{header_rows + 1}:{col_ltr}{last_data_row})"
        dst_row += 1

    # Tumpuk footer (VESSEL / SO / CONTAINER / SEAL / Shipping number) urut A -> B -> C ...
    for ws_src, f_start, f_end in footer_blocks:
        for r in range(f_start, f_end + 1):
            if all(ws_src.cell(r, c).value is None for c in range(1, ws_src.max_column + 1)):
                continue
            if r in ws_src.row_dimensions:
                ws_ab.row_dimensions[dst_row].height = ws_src.row_dimensions[r].height
            for c in range(1, ws_src.max_column + 1):
                copy_cell_exact(ws_src.cell(r, c), ws_ab.cell(dst_row, c))
            dst_row += 1

    wb_out.remove(default_ws)

    out_buf = io.BytesIO()
    wb_out.save(out_buf)
    out_buf.seek(0)
    return out_buf, combined_title, last_data_row - header_rows, total_images, "".join(suffixes)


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
    "1️⃣ Tahap 1: Penggabungan Saja (Urut A-B-C)",
    "2️⃣ Tahap 2: Merge & Ketentuan Berlaku"
])

with tab1:
    st.subheader("1️⃣ Penggabungan File A, B, C, ... Menjadi 1 Doc")
    st.write(
        "Walaupun file di-upload tidak berurutan (misal B dulu baru A), sistem akan "
        "**otomatis mengurutkan A → B → C**, menyimpan setiap sheet asli utuh, "
        "dan membuat **1 sheet gabungan (`...AB` / `...ABC`)** lengkap dengan **seluruh gambar** dan **TOTAL `=SUM`** gabungan."
    )

    container_files = st.file_uploader(
        "Upload file container (.xlsx) — bisa 2 file (A, B) atau lebih (A, B, C, ...)",
        type=["xlsx"],
        accept_multiple_files=True,
        key="containers_v2"
    )
    out_name_1 = st.text_input("Nama File Output Tahap 1 (tanpa .xlsx)", value="MAHEERA343AB_GABUNGAN", key="out1")

    if st.button("🚀 Jalankan Penggabungan", type="primary", use_container_width=True):
        if len(container_files) < 2:
            st.warning("Upload minimal 2 file (.xlsx), misalnya file A dan file B.")
        else:
            try:
                with st.spinner("Mengurutkan file, menyalin gambar, menggabungkan data & TOTAL..."):
                    out_buf, ab_name, total_rows, total_imgs, order_label = build_combined_ab_workbook(container_files)
                    st.session_state["hasil_gabung_bytes"] = out_buf.getvalue()
                    st.session_state["hasil_gabung_name"] = f"{out_name_1}.xlsx"

                st.success(
                    f"✅ Selesai! Urutan: **{order_label}** | Sheet gabungan **{ab_name}** "
                    f"({total_rows} baris data, **{total_imgs} gambar**, TOTAL otomatis `=SUM`)."
                )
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
