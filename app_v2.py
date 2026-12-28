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
st.caption("Alur terpisah: (1) Penggabungan khusus sheet PIPL货运专用 (urut A-B-C, rapat tanpa jarak), lalu (2) Pembuatan 2 sheet: ...RMB dan ...RMB SIMPLE sesuai SOP v5.")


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
    """Mengekstrak seluruh gambar 1 kali ke memori & reset img.ref agar tidak closed saat wb.save()."""
    extracted = []
    for img in getattr(ws, "_images", []):
        img_bytes = img._data()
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
    """
    Mencari baris paling bawah sebagai batas data:
    1. Prioritas utama: baris yang mengandung rumus =SUM( (meski tanpa tulisan 'TOTAL')
    2. Fallback: baris yang bertuliskan 'TOTAL'
    3. Fallback: baris tepat di atas teks VESSEL / CONTAINER NUMBER / Shipping
    """
    # 1. Cari dari bawah ke atas baris yang punya rumus =SUM(
    for r in range(ws.max_row, 2, -1):
        has_sum = any(
            isinstance(ws.cell(r, c).value, str)
            and ws.cell(r, c).value.strip().upper().startswith("=SUM(")
            for c in range(1, ws.max_column + 1)
        )
        if has_sum:
            return r

    # 2. Fallback: cari tulisan 'TOTAL'
    for r in range(ws.max_row, 2, -1):
        for c in range(1, min(ws.max_column + 1, 15)):
            val = ws.cell(r, c).value
            if isinstance(val, str) and val.strip().upper() == "TOTAL":
                return r

    # 3. Fallback: cari baris tepat di atas informasi pengiriman
    for r in range(3, ws.max_row + 1):
        for c in range(1, min(ws.max_column + 1, 15)):
            val = ws.cell(r, c).value
            if isinstance(val, str) and any(
                k in val.upper() for k in ("VESSEL:", "CONTAINER NUMBER", "SHIPPING NUM")
            ):
                return r - 1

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
    """Mengambil akhiran huruf/label seperti A, B, C dari nama file pendek maupun panjang."""
    stem = re.sub(r'\.xlsx$', '', filename, flags=re.IGNORECASE)
    stem = re.sub(r'\s*(test|final|copy)\s*$', '', stem, flags=re.IGNORECASE).strip()
    m = re.search(r'[A-Za-z]+\d+([A-Za-z])\b', stem)
    if m:
        return m.group(1).upper()
    m2 = re.search(r'([A-Za-z])$', stem)
    return m2.group(1).upper() if m2 else chr(65 + fallback_idx)


def get_col_val_safe(ws, row_idx, col_letter):
    c_idx = column_index_from_string(col_letter)
    if c_idx <= ws.max_column:
        return ws.cell(row_idx, c_idx).value
    return None


def get_col_val_merged_safe(ws, row_idx, col_letter):
    """Membaca nilai sel; jika kosong karena ter-merge vertikal, ambil dari sel paling atas merge."""
    c_idx = column_index_from_string(col_letter)
    if c_idx > ws.max_column:
        return None
    val = ws.cell(row_idx, c_idx).value
    if val not in (None, ""):
        return val
    for mr in ws.merged_cells.ranges:
        if mr.min_col <= c_idx <= mr.max_col and mr.min_row <= row_idx <= mr.max_row:
            return ws.cell(mr.min_row, mr.min_col).value
    return None


def is_numeric_price(val):
    if val is None or val == "":
        return False
    if isinstance(val, (int, float)):
        return True
    s = str(val).strip().replace(",", "")
    try:
        float(s)
        return True
    except ValueError:
        return False


# ==========================================
# TAHAP 1: PENGGABUNGAN FILE A, B, C, ...
# (HANYA SHEET PIPL货运专用 YANG DIGABUNG)
# ==========================================
TARGET_MERGE_SHEET = "PIPL货运专用"


def build_combined_ab_workbook(container_files):
    file_items = []
    for idx, f in enumerate(container_files):
        suffix = extract_suffix_label(f.name, idx)
        file_items.append((suffix, f.name.lower(), f))
    file_items.sort(key=lambda x: (x[0], x[1]))

    wb_out = openpyxl.Workbook()
    default_ws = wb_out.active

    sheets_to_merge = []
    suffixes = []
    copied_other_count = 0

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

            if base_clean.upper() == TARGET_MERGE_SHEET.upper():
                sheets_to_merge.append((f.name, suffix, base_clean, ws_src, cached_images))
            else:
                copied_other_count += 1

    if not sheets_to_merge:
        raise ValueError(f"Sheet '{TARGET_MERGE_SHEET}' tidak ditemukan di file yang diunggah.")

    combined_title = make_unique_sheet_name(f"{TARGET_MERGE_SHEET}{''.join(suffixes)}", wb_out.sheetnames)
    ws_ab = wb_out.create_sheet(title=combined_title)

    ws_first = sheets_to_merge[0][3]
    if ws_first.views.sheetView:
        ws_ab.views.sheetView[0].showGridLines = ws_first.views.sheetView[0].showGridLines
    if ws_first.freeze_panes:
        ws_ab.freeze_panes = ws_first.freeze_panes
    for col_letter, col_dim in ws_first.column_dimensions.items():
        ws_ab.column_dimensions[col_letter].width = col_dim.width
        ws_ab.column_dimensions[col_letter].hidden = col_dim.hidden

    header_rows = 2
    max_col = max(ws.max_column for _, _, _, ws, _ in sheets_to_merge)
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

    for _, _, _, ws_src, cached_images in sheets_to_merge:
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

        row_map = {}
        for r in range(header_rows + 1, data_end + 1):
            # Lewati baris kosong agar data A -> B -> C menyambung rapat tanpa jarak
            if all(ws_src.cell(r, c).value in (None, "") for c in range(1, ws_src.max_column + 1)):
                continue
            row_map[r] = dst_row
            if r in ws_src.row_dimensions:
                ws_ab.row_dimensions[dst_row].height = ws_src.row_dimensions[r].height
            for c in range(1, ws_src.max_column + 1):
                copy_cell_exact(ws_src.cell(r, c), ws_ab.cell(dst_row, c))
            dst_row += 1

        # Salin gambar berdasarkan mapping baris baru (akurat meski ada baris kosong yang dilewati)
        for img_info in cached_images:
            anchor = img_info["anchor"]
            if hasattr(anchor, "_from"):
                src_row_1 = anchor._from.row + 1
                if src_row_1 in row_map:
                    row_offset = row_map[src_row_1] - src_row_1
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
            if all(ws_src.cell(r, c).value in (None, "") for c in range(1, ws_src.max_column + 1)):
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
    return out_buf, combined_title, last_data_row - header_rows, total_images, "".join(suffixes), copied_other_count


# ==========================================
# TAHAP 2: MEMBUAT 2 SHEET (...RMB & ...RMB SIMPLE)
# ==========================================
def build_two_rmb_sheets_workbook(gabung_bytes):
    """
    SOP Terbaru (5):
    Sheet 1: {src} RMB
      - Tambah kolom di baris 2: J(Material), V(Price RMB), W(Total Amount RMB),
        X(Marks&No), AD(Picture dari C), AE(Supplier Code dari E)
      - F <- Z (Nama Simple)
      - J <- AA (Material, TANPA merge)
      - V <- AF (jika ada harga) else rumus =ROUND(S{r}*47.5%,2)
      - W <- V*S (atau V*SUM(S_start:S_end))
      - X <- CONCATENATE(" COMSTAR ", A, " BOX NO ", B)
      - Merge F, V, W mengikuti kelompok Nama Simple (pisah jika harga berbeda)

    Sheet 2: {src} RMB SIMPLE
      - Lanjutan dari {src} RMB dengan tambah kolom di baris 2:
        K(HS Code), U(Total Qty), AG(Nomor VO SGS)
      - Header baris 1-2 hitam-putih pada: A, B, C, D, F, J, K, U, X, Y, Z, AF
      - K <- AK (HS Code, pertahankan leading zero, merge ikut F)
      - U <- SUM(T_start:T_end) merge ikut F
      - X <- AF (jika ada harga) else rumus =ROUND(T{r}*47.5%,2)
      - Y <- X*T (atau X*SUM(T_start:T_end)) merge ikut F/X
      - Z <- CONCATENATE(" COMSTAR ", A, " BOX NO ", B)
      - AF <- copy picture dari C
      - AG <- AM (Nomor VO SGS, merge jika sama & berurutan; baca aman sel ter-merge)
    """
    wb = openpyxl.load_workbook(io.BytesIO(gabung_bytes), data_only=False)

    src_sheet_name = wb.sheetnames[-1]
    for name in reversed(wb.sheetnames):
        if name.upper().startswith(TARGET_MERGE_SHEET.upper()) and "RMB" not in name.upper():
            src_sheet_name = name
            break

    ws_src = wb[src_sheet_name]
    cached_images = extract_images_data(ws_src)

    rmb_name = f"{src_sheet_name} RMB"[:31]
    simple_name = f"{src_sheet_name} RMB SIMPLE"[:31]

    for old_name in (rmb_name, simple_name):
        if old_name in wb.sheetnames:
            del wb[old_name]

    thin_side = Side(style="thin", color="000000")
    all_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    center_middle_wrap = Alignment(horizontal="center", vertical="center", wrap_text=True)
    header_black_fill = PatternFill(fill_type="solid", start_color="000000", end_color="000000")
    header_white_font = Font(color="FFFFFF", bold=True)

    header_rows = 2
    data_start = header_rows + 1
    t_row_src = find_total_row(ws_src)
    data_end_src = (t_row_src - 1) if t_row_src else ws_src.max_row
    col_C_0 = 2

    row_meta = {}
    for r in range(data_start, data_end_src + 1):
        val_z = get_col_val_merged_safe(ws_src, r, "Z")
        val_aa = get_col_val_merged_safe(ws_src, r, "AA")
        val_af = get_col_val_merged_safe(ws_src, r, "AF")
        has_af_price = is_numeric_price(val_af)
        row_meta[r] = {
            "nama_simple": val_z if val_z not in (None, "") else "",
            "material": val_aa,
            "has_af_price": has_af_price,
            "af_price": val_af,
            "hs_code": get_col_val_merged_safe(ws_src, r, "AK"),
            "vo_sgs": get_col_val_merged_safe(ws_src, r, "AM"),
        }

    # ------------------------------------------
    # SHEET 1: {src} RMB
    # ------------------------------------------
    ws_rmb = wb.create_sheet(title=rmb_name)
    copy_sheet_exact(ws_src, ws_rmb, cached_images)

    insert_rmb = [
        (10, "Material"),          # J
        (22, "Price RMB"),         # V
        (23, "Total Amount RMB"),  # W
        (24, "Marks&No"),          # X
        (30, "Picture"),           # AD
        (31, "Supplier Code"),     # AE
    ]
    for col_idx, header_title in insert_rmb:
        ws_rmb.insert_cols(col_idx)
        ws_rmb.cell(2, col_idx).value = header_title
        ws_rmb.column_dimensions[get_column_letter(col_idx)].width = 16
        for r in range(1, data_end_src + 1):
            c = ws_rmb.cell(r, col_idx)
            c.border = copy.copy(all_border)
            c.alignment = copy.copy(center_middle_wrap)

    c_E = column_index_from_string("E")
    c_F = column_index_from_string("F")
    c_J = column_index_from_string("J")
    c_V = column_index_from_string("V")
    c_W = column_index_from_string("W")
    c_X = column_index_from_string("X")
    c_AD = column_index_from_string("AD")
    c_AE = column_index_from_string("AE")

    for r in range(data_start, data_end_src + 1):
        m = row_meta[r]
        if m["nama_simple"] != "":
            ws_rmb.cell(r, c_F).value = m["nama_simple"]
        ws_rmb.cell(r, c_J).value = m["material"] if m["material"] is not None else ""
        if m["has_af_price"]:
            ws_rmb.cell(r, c_V).value = m["af_price"]
        else:
            ws_rmb.cell(r, c_V).value = f"=ROUND(S{r}*47.5%,2)"
        ws_rmb.cell(r, c_X).value = f'=CONCATENATE(" COMSTAR ",A{r}," BOX NO ",B{r})'
        ws_rmb.cell(r, c_AE).value = ws_rmb.cell(r, c_E).value

    rmb_conflicts = []
    r = data_start
    while r <= data_end_src:
        sn = ws_rmb.cell(r, c_F).value
        sn_str = str(sn).strip() if sn is not None else ""
        if not sn_str:
            ws_rmb.cell(r, c_W).value = f"=V{r}*S{r}"
            r += 1
            continue

        end_sn = r
        while end_sn + 1 <= data_end_src:
            nxt = ws_rmb.cell(end_sn + 1, c_F).value
            if (str(nxt).strip() if nxt is not None else "") == sn_str:
                end_sn += 1
            else:
                break

        prices = {str(ws_rmb.cell(rr, c_V).value).strip() for rr in range(r, end_sn + 1)}
        if len(prices) > 1:
            rmb_conflicts.append(f"[RMB] Baris {r}–{end_sn} ({sn_str}): harga berbeda {sorted(prices)}")

        sub_r = r
        while sub_r <= end_sn:
            sub_p = str(ws_rmb.cell(sub_r, c_V).value).strip()
            sub_end = sub_r
            while sub_end + 1 <= end_sn and str(ws_rmb.cell(sub_end + 1, c_V).value).strip() == sub_p:
                sub_end += 1

            if sub_end > sub_r:
                ws_rmb.merge_cells(start_row=sub_r, start_column=c_F, end_row=sub_end, end_column=c_F)
                ws_rmb.merge_cells(start_row=sub_r, start_column=c_V, end_row=sub_end, end_column=c_V)
                ws_rmb.merge_cells(start_row=sub_r, start_column=c_W, end_row=sub_end, end_column=c_W)
                ws_rmb.cell(sub_r, c_W).value = f"=V{sub_r}*SUM(S{sub_r}:S{sub_end})"
            else:
                ws_rmb.cell(sub_r, c_W).value = f"=V{sub_r}*S{sub_r}"
            sub_r = sub_end + 1
        r = end_sn + 1

    col_AD_0 = c_AD - 1
    pic_ad = 0
    for img_info in cached_images:
        if hasattr(img_info["anchor"], "_from") and img_info["anchor"]._from.col == col_C_0:
            ws_rmb.add_image(build_image_from_cache(img_info, row_offset=0, col_offset=(col_AD_0 - col_C_0)))
            pic_ad += 1

    if t_row_src:
        ws_rmb.cell(t_row_src, c_W).value = f"=SUM(W{data_start}:W{data_end_src})"
        ws_rmb.cell(t_row_src, c_W).border = copy.copy(all_border)
        ws_rmb.cell(t_row_src, c_W).alignment = copy.copy(center_middle_wrap)

    # ------------------------------------------
    # SHEET 2: {src} RMB SIMPLE
    # ------------------------------------------
    ws_smp = wb.create_sheet(title=simple_name)
    copy_sheet_exact(ws_src, ws_smp, cached_images)

    insert_simple = [
        (10, "Material"),          # J
        (11, "HS Code"),           # K
        (21, "Total Qty"),         # U
        (24, "Price RMB"),         # X
        (25, "Total Amount RMB"),  # Y
        (26, "Marks&No"),          # Z
        (32, "Picture"),           # AF
        (33, "Nomor VO SGS"),      # AG
    ]
    for col_idx, header_title in insert_simple:
        ws_smp.insert_cols(col_idx)
        ws_smp.cell(2, col_idx).value = header_title
        ws_smp.column_dimensions[get_column_letter(col_idx)].width = 16
        for r in range(1, data_end_src + 1):
            c = ws_smp.cell(r, col_idx)
            c.border = copy.copy(all_border)
            c.alignment = copy.copy(center_middle_wrap)

    black_header_cols = ["A", "B", "C", "D", "F", "J", "K", "U", "X", "Y", "Z", "AF"]
    for col_ltr in black_header_cols:
        c_idx = column_index_from_string(col_ltr)
        for hr in (1, 2):
            cell = ws_smp.cell(hr, c_idx)
            cell.fill = copy.copy(header_black_fill)
            cell.font = copy.copy(header_white_font)
            cell.border = copy.copy(all_border)
            cell.alignment = copy.copy(center_middle_wrap)

    s_F = column_index_from_string("F")
    s_J = column_index_from_string("J")
    s_K = column_index_from_string("K")
    s_U = column_index_from_string("U")
    s_X = column_index_from_string("X")
    s_Y = column_index_from_string("Y")
    s_Z = column_index_from_string("Z")
    s_AF = column_index_from_string("AF")
    s_AG = column_index_from_string("AG")

    for r in range(data_start, data_end_src + 1):
        m = row_meta[r]
        if m["nama_simple"] != "":
            ws_smp.cell(r, s_F).value = m["nama_simple"]
        ws_smp.cell(r, s_J).value = m["material"] if m["material"] is not None else ""
        if m["hs_code"] not in (None, ""):
            hc = ws_smp.cell(r, s_K)
            hc.value = str(m["hs_code"]).strip()
            hc.number_format = "@"
        else:
            ws_smp.cell(r, s_K).value = ""
        if m["has_af_price"]:
            ws_smp.cell(r, s_X).value = m["af_price"]
        else:
            ws_smp.cell(r, s_X).value = f"=ROUND(T{r}*47.5%,2)"
        ws_smp.cell(r, s_Z).value = f'=CONCATENATE(" COMSTAR ",A{r}," BOX NO ",B{r})'
        ws_smp.cell(r, s_AG).value = str(m["vo_sgs"]).strip() if m["vo_sgs"] not in (None, "") else ""

    simple_conflicts = []
    r = data_start
    while r <= data_end_src:
        nv = ws_smp.cell(r, s_F).value
        nv_str = str(nv).strip() if nv is not None else ""
        if not nv_str:
            ws_smp.cell(r, s_U).value = f"=T{r}"
            ws_smp.cell(r, s_Y).value = f"=X{r}*T{r}"
            r += 1
            continue

        end_nv = r
        while end_nv + 1 <= data_end_src:
            nxt = ws_smp.cell(end_nv + 1, s_F).value
            if (str(nxt).strip() if nxt is not None else "") == nv_str:
                end_nv += 1
            else:
                break

        prices = {str(ws_smp.cell(rr, s_X).value).strip() for rr in range(r, end_nv + 1)}
        if len(prices) > 1:
            simple_conflicts.append(f"[RMB SIMPLE] Baris {r}–{end_nv} ({nv_str}): harga berbeda {sorted(prices)}")

        sub_r = r
        while sub_r <= end_nv:
            sub_p = str(ws_smp.cell(sub_r, s_X).value).strip()
            sub_end = sub_r
            while sub_end + 1 <= end_nv and str(ws_smp.cell(sub_end + 1, s_X).value).strip() == sub_p:
                sub_end += 1

            if sub_end > sub_r:
                ws_smp.merge_cells(start_row=sub_r, start_column=s_F, end_row=sub_end, end_column=s_F)
                ws_smp.merge_cells(start_row=sub_r, start_column=s_K, end_row=sub_end, end_column=s_K)
                ws_smp.merge_cells(start_row=sub_r, start_column=s_U, end_row=sub_end, end_column=s_U)
                ws_smp.merge_cells(start_row=sub_r, start_column=s_X, end_row=sub_end, end_column=s_X)
                ws_smp.merge_cells(start_row=sub_r, start_column=s_Y, end_row=sub_end, end_column=s_Y)
                ws_smp.cell(sub_r, s_U).value = f"=SUM(T{sub_r}:T{sub_end})"
                ws_smp.cell(sub_r, s_Y).value = f"=X{sub_r}*SUM(T{sub_r}:T{sub_end})"
            else:
                ws_smp.cell(sub_r, s_U).value = f"=SUM(T{sub_r}:T{sub_r})"
                ws_smp.cell(sub_r, s_Y).value = f"=X{sub_r}*T{sub_r}"
            sub_r = sub_end + 1
        r = end_nv + 1

    r = data_start
    while r <= data_end_src:
        vo_val = ws_smp.cell(r, s_AG).value
        vo_str = str(vo_val).strip() if vo_val is not None else ""
        if not vo_str:
            r += 1
            continue
        vo_end = r
        while vo_end + 1 <= data_end_src:
            nxt_vo = ws_smp.cell(vo_end + 1, s_AG).value
            if (str(nxt_vo).strip() if nxt_vo is not None else "") == vo_str:
                vo_end += 1
            else:
                break
        if vo_end > r:
            ws_smp.merge_cells(start_row=r, start_column=s_AG, end_row=vo_end, end_column=s_AG)
        r = vo_end + 1

    col_AF_0 = s_AF - 1
    pic_af = 0
    for img_info in cached_images:
        if hasattr(img_info["anchor"], "_from") and img_info["anchor"]._from.col == col_C_0:
            ws_smp.add_image(build_image_from_cache(img_info, row_offset=0, col_offset=(col_AF_0 - col_C_0)))
            pic_af += 1

    if t_row_src:
        ws_smp.cell(t_row_src, s_U).value = f"=SUM(U{data_start}:U{data_end_src})"
        ws_smp.cell(t_row_src, s_Y).value = f"=SUM(Y{data_start}:Y{data_end_src})"
        for c_idx in (s_U, s_Y):
            ws_smp.cell(t_row_src, c_idx).border = copy.copy(all_border)
            ws_smp.cell(t_row_src, c_idx).alignment = copy.copy(center_middle_wrap)

    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)

    vo_filled = sum(1 for r in range(data_start, data_end_src + 1) if row_meta[r]["vo_sgs"] not in (None, ""))
    stats = {
        "source_sheet": src_sheet_name,
        "rmb_sheet": rmb_name,
        "simple_sheet": simple_name,
        "data_rows": data_end_src - data_start + 1,
        "images_c": sum(1 for im in cached_images if hasattr(im["anchor"], "_from") and im["anchor"]._from.col == col_C_0),
        "images_ad": pic_ad,
        "images_af": pic_af,
        "vo_filled": vo_filled,
        "conflicts": rmb_conflicts + simple_conflicts,
    }
    return out_buf, stats


# ==========================================
# SIDEBAR: MASTERDATA & TEMPLATE
# ==========================================
with st.sidebar:
    st.header("⚙️ Masterdata Ensiklopedia SKU")
    master_file = st.file_uploader(
        "Upload Ensiklopedia SKU (.xlsx / .csv) — opsional",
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
    "1️⃣ Tahap 1: Penggabungan PIPL货运专用 (Urut A-B-C)",
    "2️⃣ Tahap 2: Sheet RMB & RMB SIMPLE (SOP v5)"
])

with tab1:
    st.subheader("1️⃣ Penggabungan Khusus Sheet `PIPL货运专用`")
    st.write(
        "Walaupun file memiliki banyak sheet (`SUMMARY总表`, `stuff position打印清单`, `装柜位置`, "
        "`photo of red position+seal`, `pi`), **yang digabungkan hanya sheet `PIPL货运专用`**. "
        "Deteksi baris bawah otomatis membaca rumus **`=SUM(`** (meski tanpa teks `"TOTAL"`), "
        "dan baris kosong otomatis dilewati agar data A → B → C menyambung rapat."
    )

    container_files = st.file_uploader(
        "Upload file container (.xlsx) — bisa 2 file (A, B) atau lebih (A, B, C, ...)",
        type=["xlsx"],
        accept_multiple_files=True,
        key="containers_v2"
    )
    out_name_1 = st.text_input("Nama File Output Tahap 1 (tanpa .xlsx)", value="MAHEERA344AB_GABUNGAN", key="out1")

    if st.button("🚀 Jalankan Penggabungan", type="primary", use_container_width=True):
        if len(container_files) < 2:
            st.warning("Upload minimal 2 file (.xlsx), misalnya file A dan file B.")
        else:
            try:
                with st.spinner("Mengurutkan file, menyalin seluruh sheet asli, menggabungkan PIPL货运专用..."):
                    out_buf, ab_name, total_rows, total_imgs, order_label, other_cnt = build_combined_ab_workbook(container_files)
                    st.session_state["hasil_gabung_bytes"] = out_buf.getvalue()
                    st.session_state["hasil_gabung_name"] = f"{out_name_1}.xlsx"

                st.success(
                    f"✅ Selesai! Urutan: **{order_label}** | Sheet gabungan **{ab_name}** "
                    f"({total_rows} baris data rapat, **{total_imgs} gambar**, TOTAL otomatis `=SUM`). "
                    f"Sheet lain yang disalin utuh: **{other_cnt}** sheet."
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
    st.subheader("2️⃣ Proses 2 Sheet: `... RMB` & `... RMB SIMPLE` (SOP v5)")
    st.write(
        "Mengambil sheet gabungan **`PIPL货运专用AB`** dari **Tahap 1** (otomatis tersimpan) atau upload manual, "
        "lalu membuat **2 sheet baru**: **`{sheet} RMB`** dan **`{sheet} RMB SIMPLE`** "
        "dengan fallback harga `=ROUND(S*47.5%,2)` saat kolom AF kosong, "
        "merge vertikal (tanpa merge Material), header hitam-putih, dan salinan gambar."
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

    if st.button("✨ Buat 2 Sheet (RMB & RMB SIMPLE)", type="primary", use_container_width=True):
        if not gabung_bytes:
            st.warning("File gabungan belum tersedia.")
        else:
            try:
                with st.spinner("Membuat sheet RMB & RMB SIMPLE sesuai SOP v5..."):
                    out_final, stats = build_two_rmb_sheets_workbook(gabung_bytes)

                st.success(
                    f"✅ 2 Sheet berhasil dibuat dari `{stats['source_sheet']}`:\n"
                    f"- **`{stats['rmb_sheet']}`** (Picture C: **{stats['images_c']}**, AD: **{stats['images_ad']}**)\n"
                    f"- **`{stats['simple_sheet']}`** (Picture C: **{stats['images_c']}**, AF: **{stats['images_af']}** | VO SGS terisi: **{stats['vo_filled']}** baris)"
                )
                if stats["conflicts"]:
                    st.warning(
                        "⚠️ Ditemukan kelompok dengan **Nama Simple / Short name sama tetapi harga berbeda** "
                        "(merge dipisahkan otomatis per harga untuk konfirmasi):\n\n"
                        + "\n".join(f"- {c}" for c in stats["conflicts"])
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
