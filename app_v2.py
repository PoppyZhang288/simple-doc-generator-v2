import copy
import io
import re
import traceback
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter
import streamlit as st

st.set_page_config(page_title="Simple Doc v2 (2-Step)", page_icon="🗂️", layout="wide")
st.title("🗂️ Simple Doc Automation v2")
st.caption("Alur terpisah: (1) Penggabungan file asli secara utuh + urut A-B-C + TOTAL gabungan, lalu (2) Proses sheet RMB SIMPLE sesuai SOP.")


# ==========================================
# HELPER UMUM
# ==========================================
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
    """Mengekstrak seluruh gambar 1 kali ke memori agar tidak gagal saat disalin berkali-kali."""
    extracted = []
    for img in getattr(ws, "_images", []):
        img_bytes = img._data()
        # Reset stream gambar asli agar tidak tertutup saat wb.save()
        img.ref = io.BytesIO(img_bytes)
        anchor_copy = copy.deepcopy(img.anchor)
        extracted.append({
            "bytes": img_bytes,
            "width": img.width,
            "height": img.height,
            "anchor": anchor_copy,
        })
    return extracted


def build_image_from_cache(img_info, row_offset=0, col_offset=0):
    """Membuat objek XLImage baru dari cache bytes dengan pergeseran baris/kolom."""
    new_img = XLImage(io.BytesIO(img_info["bytes"]))
    new_img.width = img_info["width"]
    new_img.height = img_info["height"]

    anchor = copy.deepcopy(img_info["anchor"])
    if isinstance(anchor, OneCellAnchor):
        anchor._from.row += row_offset
        anchor._from.col += col_offset
    elif isinstance(anchor, TwoCellAnchor):
        anchor._from.row += row_offset
        anchor.to.row += row_offset
        anchor._from.col += col_offset
        anchor.to.col += col_offset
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
        ws_dst.add_image(build_image_from_cache(img_info, row_offset=0, col_offset=0))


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


# ==========================================
# TAHAP 1: PENGGABUNGAN FILE A, B, C, ...
# ==========================================
def build_combined_ab_workbook(container_files):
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

    first_base = parsed_sheets[0][2]
    combined_title = make_unique_sheet_name(f"{first_base}{''.join(suffixes)}", wb_out.sheetnames)
    ws_ab = wb_out.create_sheet(title=combined_title)

    ws_first = parsed_sheets[0][3]
    if ws_first.views.sheetView:
        ws_ab.views.sheetView[0].showGridLines = ws_first.views.sheetView[0].showGridLines
    if ws_first.freeze_panes:
        ws_ab.freeze_panes = ws_first.freeze_panes
    for col_letter, col_dim in ws_first.column_dimensions.items():
        ws_ab.column_dimensions[col_letter].width = col_dim.width
        ws_ab.column_dimensions[col_letter].hidden = col_dim.hidden

    header_rows = 2
    max_col = max(ws.max_column for _, _, _, ws, _ in parsed_sheets)
    for r in range(1, header_rows + 1):
        if r in ws_first.row_dimensions:
            ws_ab.row_dimensions[r].height = ws_first.row_dimensions[r].height
        for c in range(1, max_col + 1):
            copy_cell_exact(ws_first.cell(r, c), ws_ab.cell(r, c))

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

        for r in range(header_rows + 1, data_end + 1):
            if r in ws_src.row_dimensions:
                ws_ab.row_dimensions[dst_row].height = ws_src.row_dimensions[r].height
            for c in range(1, ws_src.max_column + 1):
                copy_cell_exact(ws_src.cell(r, c), ws_ab.cell(dst_row, c))
            dst_row += 1

        for img_info in cached_images:
            anchor = img_info["anchor"]
            if hasattr(anchor, "_from"):
                img_row_0 = anchor._from.row
                if header_rows <= img_row_0 < data_end:
                    ws_ab.add_image(build_image_from_cache(img_info, row_offset=row_offset, col_offset=0))
                    total_images += 1

    last_data_row = dst_row - 1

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
# TAHAP 2: PEMBUATAN SHEET RMB SIMPLE (SOP)
# ==========================================
def build_rmb_simple_workbook(gabung_bytes):
    """
    Membuat sheet 'RMB SIMPLE' sesuai SOP PEMBUATAN SHEET RMB50 SIMPLE:
    1. Penambahan kolom pada posisi akhir:
       J=Material, K=HS Code, U=Total Qty, X=Price RMB, Y=Total Amount RMB,
       Z=Marks&No, AF=Picture, AG=Nomor VO SGS
    2. Header baris 1-2 background hitam & teks putih pada kolom:
       A, B, C, D, F, J, K, U, X, Y, Z, AF
    3. Mapping sumber (setelah geser kolom atau fallback posisi asli):
       F <- AH (Nama Simple), J <- AI (Material), K <- AL (HS Code),
       X <- AM (Price RMB), U <- SUM(T), Y <- X * SUM(T),
       Z <- CONCATENATE(" COMSTAR ", A, " BOX NO ", B),
       AF <- copy seluruh picture dari C, AG <- Nomor VO SGS (kosong jika tidak ada)
    4. Merge vertikal F, U, X, Y mengikuti kelompok Nama Simple yang sama
       (dipisah jika Price RMB berbeda dalam kelompok yang sama).
    """
    wb = openpyxl.load_workbook(io.BytesIO(gabung_bytes), data_only=False)

    # Pilih sheet sumber: sheet terakhir (AB/ABC) jika ada
    src_sheet_name = wb.sheetnames[-1]
    ws_src = wb[src_sheet_name]
    cached_images = extract_images_data(ws_src)

    # Hapus sheet RMB SIMPLE lama jika sebelumnya sudah ada
    rmb_name = "RMB SIMPLE"
    if rmb_name in wb.sheetnames:
        del wb[rmb_name]

    ws = wb.create_sheet(title=rmb_name)
    copy_sheet_exact(ws_src, ws, cached_images)

    # Styling standar SOP
    thin_side = Side(style="thin", color="000000")
    all_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    center_middle_wrap = Alignment(horizontal="center", vertical="center", wrap_text=True)
    header_black_fill = PatternFill(fill_type="solid", start_color="000000", end_color="000000")
    header_white_font = Font(color="FFFFFF", bold=True)

    header_rows = 2
    t_row = find_total_row(ws)
    data_end = (t_row - 1) if t_row else ws.max_row
    data_start = header_rows + 1

    # 1. Baca data sumber sebelum menyisipkan kolom baru
    #    (di sheet gabungan asli, kolom AH=34, AI=35, AL=38, AM=39 jika ada)
    def get_src_col_val(row_idx, col_letter):
        c_idx = column_index_from_string(col_letter)
        if c_idx <= ws_src.max_column:
            return ws_src.cell(row_idx, c_idx).value
        return None

    row_meta = {}
    for r in range(data_start, data_end + 1):
        row_meta[r] = {
            "nama_simple": get_src_col_val(r, "AH"),
            "material": get_src_col_val(r, "AI"),
            "hs_code": get_src_col_val(r, "AL"),
            "price_rmb": get_src_col_val(r, "AM"),
        }

    # 2. Sisipkan kolom tambahan secara berurutan agar posisi akhir PERSIS sesuai SOP:
    #    Posisi akhir: J(10)=Material, K(11)=HS Code, U(21)=Total Qty,
    #    X(24)=Price RMB, Y(25)=Total Amount RMB, Z(26)=Marks&No, AF(32)=Picture, AG(33)=Nomor VO SGS
    insert_positions = [
        (10, "Material"),          # J
        (11, "HS Code"),           # K
        (21, "Total Qty"),         # U
        (24, "Price RMB"),         # X
        (25, "Total Amount RMB"),  # Y
        (26, "Marks&No"),          # Z
        (32, "Picture"),           # AF
        (33, "Nomor VO SGS"),      # AG
    ]

    # Sisipkan kolom satu per satu dari kiri ke kanan (header diisi & diberi border)
    for col_idx, header_title in insert_positions:
        ws.insert_cols(col_idx)
        ws.cell(1, col_idx).value = header_title
        ws.cell(2, col_idx).value = header_title
        ws.column_dimensions[get_column_letter(col_idx)].width = 16

    # 3. Format header baris 1 dan 2 sesuai SOP (background hitam, tulisan putih)
    black_header_cols = ["A", "B", "C", "D", "F", "J", "K", "U", "X", "Y", "Z", "AF"]
    for col_ltr in black_header_cols:
        c_idx = column_index_from_string(col_ltr)
        for hr in (1, 2):
            cell = ws.cell(hr, c_idx)
            cell.fill = copy.copy(header_black_fill)
            cell.font = copy.copy(header_white_font)
            cell.border = copy.copy(all_border)
            cell.alignment = copy.copy(center_middle_wrap)

    # All Borders + Center + Middle + Wrap Text untuk kolom tambahan (header & data)
    added_col_indices = [idx for idx, _ in insert_positions]
    for c_idx in added_col_indices:
        for r in range(1, data_end + 1):
            cell = ws.cell(r, c_idx)
            cell.border = copy.copy(all_border)
            cell.alignment = copy.copy(center_middle_wrap)

    # 4. Isi kolom F, J, K, U, X, Y, Z, AG per baris data
    col_F = column_index_from_string("F")
    col_J = column_index_from_string("J")
    col_K = column_index_from_string("K")
    col_U = column_index_from_string("U")
    col_X = column_index_from_string("X")
    col_Y = column_index_from_string("Y")
    col_Z = column_index_from_string("Z")
    col_AG = column_index_from_string("AG")

    for r in range(data_start, data_end + 1):
        meta = row_meta[r]

        # F: Short name <- AH (Nama Simple)
        if meta["nama_simple"] not in (None, ""):
            ws.cell(r, col_F).value = meta["nama_simple"]

        # J: Material <- AI
        ws.cell(r, col_J).value = meta["material"] if meta["material"] is not None else ""

        # K: HS Code <- AL (pertahankan leading zero sebagai teks)
        hs_val = meta["hs_code"]
        if hs_val not in (None, ""):
            hs_cell = ws.cell(r, col_K)
            hs_cell.value = str(hs_val).strip()
            hs_cell.number_format = "@"
        else:
            ws.cell(r, col_K).value = ""

        # X: Price RMB <- AM
        ws.cell(r, col_X).value = meta["price_rmb"] if meta["price_rmb"] is not None else ""

        # Z: Marks&No <- CONCATENATE(" COMSTAR ", A, " BOX NO ", B)
        ws.cell(r, col_Z).value = f'=CONCATENATE(" COMSTAR ",A{r}," BOX NO ",B{r})'

        # AG: Nomor VO SGS (kosong jika tidak tersedia)
        ws.cell(r, col_AG).value = ""

    # 5. Merge vertikal F, U, X, Y berdasarkan kelompok Nama Simple yang sama
    #    (jika harga berbeda dalam Nama Simple yang sama, pisah kelompok & catat peringatan)
    price_conflicts = []
    r = data_start
    while r <= data_end:
        name_val = ws.cell(r, col_F).value
        name_str = str(name_val).strip() if name_val is not None else ""
        price_val = ws.cell(r, col_X).value

        if not name_str:
            # Jangan merge kelompok yang Nama Simple-nya kosong
            ws.cell(r, col_U).value = f"=T{r}"
            ws.cell(r, col_Y).value = f"=X{r}*T{r}"
            r += 1
            continue

        # Cari rentang baris berurutan dengan Nama Simple sama
        end_name = r
        while end_name + 1 <= data_end:
            next_name = ws.cell(end_name + 1, col_F).value
            if (str(next_name).strip() if next_name is not None else "") == name_str:
                end_name += 1
            else:
                break

        # Cek apakah dalam rentang Nama Simple tersebut ada harga berbeda
        prices_in_group = {
            str(ws.cell(rr, col_X).value).strip()
            for rr in range(r, end_name + 1)
        }
        if len(prices_in_group) > 1:
            price_conflicts.append(f"Baris {r}–{end_name} ({name_str}): harga berbeda {sorted(prices_in_group)}")

        # Merge dipisah berdasarkan kombinasi (Nama Simple, Price RMB)
        sub_r = r
        while sub_r <= end_name:
            sub_price = str(ws.cell(sub_r, col_X).value).strip()
            sub_end = sub_r
            while sub_end + 1 <= end_name:
                nxt_price = str(ws.cell(sub_end + 1, col_X).value).strip()
                if nxt_price == sub_price:
                    sub_end += 1
                else:
                    break

            if sub_end > sub_r:
                ws.merge_cells(start_row=sub_r, start_column=col_F, end_row=sub_end, end_column=col_F)
                ws.merge_cells(start_row=sub_r, start_column=col_U, end_row=sub_end, end_column=col_U)
                ws.merge_cells(start_row=sub_r, start_column=col_X, end_row=sub_end, end_column=col_X)
                ws.merge_cells(start_row=sub_r, start_column=col_Y, end_row=sub_end, end_column=col_Y)
                ws.cell(sub_r, col_U).value = f"=SUM(T{sub_r}:T{sub_end})"
                ws.cell(sub_r, col_Y).value = f"=X{sub_r}*SUM(T{sub_r}:T{sub_end})"
            else:
                ws.cell(sub_r, col_U).value = f"=SUM(T{sub_r}:T{sub_r})"
                ws.cell(sub_r, col_Y).value = f"=X{sub_r}*T{sub_r}"

            sub_r = sub_end + 1

        r = end_name + 1

    # 6. Salin seluruh picture dari kolom C (index 2) ke kolom AF (index 31)
    #    Picture asli di kolom C tetap dipertahankan.
    col_C_0 = 2
    col_AF_0 = column_index_from_string("AF") - 1
    pic_copied_count = 0
    for img_info in cached_images:
        anchor = img_info["anchor"]
        if hasattr(anchor, "_from") and anchor._from.col == col_C_0:
            ws.add_image(
                build_image_from_cache(img_info, row_offset=0, col_offset=(col_AF_0 - col_C_0))
            )
            pic_copied_count += 1

    # 7. Hitung total kolom tambahan U dan Y pada baris TOTAL
    if t_row:
        ws.cell(t_row, col_U).value = f"=SUM(U{data_start}:U{data_end})"
        ws.cell(t_row, col_Y).value = f"=SUM(Y{data_start}:Y{data_end})"
        for c_idx in (col_U, col_Y):
            ws.cell(t_row, c_idx).border = copy.copy(all_border)
            ws.cell(t_row, c_idx).alignment = copy.copy(center_middle_wrap)

    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)

    stats = {
        "source_sheet": src_sheet_name,
        "data_rows": data_end - data_start + 1,
        "images_c": sum(1 for im in cached_images if hasattr(im["anchor"], "_from") and im["anchor"]._from.col == col_C_0),
        "images_af": pic_copied_count,
        "price_conflicts": price_conflicts,
    }
    return out_buf, stats


# ==========================================
# SIDEBAR: MASTERDATA & TEMPLATE
# ==========================================
with st.sidebar:
    st.header("⚙️ Masterdata Ensiklopedia SKU")
    master_file = st.file_uploader(
        "Upload Ensiklopedia SKU (.xlsx / .csv) — opsional jika AH/AI/AL/AM sudah ada di file gabungan",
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
    "2️⃣ Tahap 2: Sheet RMB SIMPLE (Sesuai SOP)"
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
    st.subheader("2️⃣ Proses Sheet RMB SIMPLE (Sesuai SOP)")
    st.write(
        "Mengambil file gabungan dari **Tahap 1** (otomatis tersimpan) atau upload manual, "
        "lalu membuat sheet **`RMB SIMPLE`** sesuai ketentuan kolom, warna header hitam-putih, "
        "rumus, merge vertikal, dan salinan gambar kolom **C → AF**."
    )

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

    out_name_2 = st.text_input("Nama File Output Akhir (tanpa .xlsx)", value="SIMPLE_DOC_RMB_SIMPLE_FINAL", key="out2")

    if st.button("✨ Buat Sheet RMB SIMPLE", type="primary", use_container_width=True):
        if not gabung_bytes:
            st.warning("File gabungan belum tersedia.")
        else:
            try:
                with st.spinner("Membuat sheet RMB SIMPLE sesuai SOP..."):
                    out_final, stats = build_rmb_simple_workbook(gabung_bytes)

                st.success(
                    f"✅ Sheet **RMB SIMPLE** selesai dibuat dari `{stats['source_sheet']}` "
                    f"({stats['data_rows']} baris data | Picture kolom C: **{stats['images_c']}**, "
                    f"kolom AF: **{stats['images_af']}**)."
                )
                if stats["price_conflicts"]:
                    st.warning(
                        "⚠️ Ditemukan kelompok dengan **Nama Simple sama tetapi harga berbeda** "
                        "(merge dipisahkan otomatis per harga untuk konfirmasi):\n\n"
                        + "\n".join(f"- {c}" for c in stats["price_conflicts"])
                    )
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
