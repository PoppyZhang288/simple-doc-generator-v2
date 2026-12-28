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
st.caption("Alur terpisah: (1) Penggabungan khusus sheet PIPL货运专用 (urut A-B-C, rapat tanpa jarak), lalu (2) Pembuatan 2 sheet: ...RMB dan ...RMB SIMPLE sesuai template final & Validasi 7.2–7.3.")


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
    Mencari baris paling bawah sebagai batas data (untuk sheet container A, B, C):
    1. Prioritas utama: baris yang mengandung rumus =SUM( (meski tanpa tulisan 'TOTAL')
    2. Fallback: baris yang bertuliskan 'TOTAL'
    3. Fallback: baris tepat di atas teks VESSEL / CONTAINER NUMBER / Shipping
    """
    for r in range(ws.max_row, 2, -1):
        has_sum = any(
            isinstance(ws.cell(r, c).value, str)
            and ws.cell(r, c).value.strip().upper().startswith("=SUM(")
            for c in range(1, ws.max_column + 1)
        )
        if has_sum:
            return r

    for r in range(ws.max_row, 2, -1):
        for c in range(1, min(ws.max_column + 1, 15)):
            val = ws.cell(r, c).value
            if isinstance(val, str) and val.strip().upper() == "TOTAL":
                return r

    for r in range(3, ws.max_row + 1):
        for c in range(1, min(ws.max_column + 1, 15)):
            val = ws.cell(r, c).value
            if isinstance(val, str) and any(
                k in val.upper() for k in ("VESSEL:", "CONTAINER NUMBER", "SHIPPING NUM")
            ):
                return r - 1

    return None


def find_data_total_row(ws):
    """Mencari baris TOTAL utama tepat di bawah data (dari atas ke bawah), bukan rekap paling bawah."""
    for r in range(3, ws.max_row + 1):
        for c in range(1, min(ws.max_column + 1, 15)):
            val = ws.cell(r, c).value
            if isinstance(val, str) and val.strip().upper() == "TOTAL":
                return r
        has_sum = any(
            isinstance(ws.cell(r, c).value, str)
            and ws.cell(r, c).value.strip().upper().startswith("=SUM(")
            for c in range(1, ws.max_column + 1)
        )
        if has_sum:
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
    """Mengambil akhiran huruf/label seperti A, B, C dari nama file pendek maupun panjang."""
    stem = re.sub(r'\.xlsx$', '', filename, flags=re.IGNORECASE)
    stem = re.sub(r'\s*(test|final|copy)\s*$', '', stem, flags=re.IGNORECASE).strip()
    m = re.search(r'[A-Za-z]+\d+([A-Za-z])\b', stem)
    if m:
        return m.group(1).upper()
    m2 = re.search(r'([A-Za-z])$', stem)
    return m2.group(1).upper() if m2 else chr(65 + fallback_idx)


def build_output_filename(container_files):
    """Membuat nama file output otomatis dari file yang diupload, mis. MAHEERA344A + MAHEERA344B -> MAHEERA344AB."""
    if not container_files:
        return ""
    file_items = []
    for idx, f in enumerate(container_files):
        stem = re.sub(r'\.xlsx$', '', f.name, flags=re.IGNORECASE)
        stem = re.sub(r'\s*(test|final|copy)\s*$', '', stem, flags=re.IGNORECASE).strip()
        m = re.search(r'^([A-Za-z]+\d+)([A-Za-z])\b', stem)
        if m:
            base, suffix = m.group(1).upper(), m.group(2).upper()
        else:
            suffix = extract_suffix_label(f.name, idx)
            base = re.sub(r'[A-Za-z]$', '', stem).strip().upper() or stem.upper()
        file_items.append((suffix, base, f.name.lower()))
    file_items.sort(key=lambda x: (x[0], x[2]))
    base_name = file_items[0][1]
    suffixes = "".join(item[0] for item in file_items)
    return f"{base_name}{suffixes}"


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


def map_col_after_inserts(old_col, insert_cols_list):
    """Menghitung indeks kolom baru setelah serangkaian insert_cols dijalankan berurutan."""
    new_col = old_col
    for pos in insert_cols_list:
        if pos <= new_col:
            new_col += 1
    return new_col


def shift_formula_columns(formula, insert_positions):
    """Menggeser seluruh referensi kolom di dalam rumus Excel setelah insert_cols."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula

    parts = re.split(r'(".*?")', formula)
    cell_ref_pattern = re.compile(r'(?<![A-Za-z0-9_])(\$?)([A-Z]{1,3})(\$?\d+)(?![A-Za-z0-9_])')

    def replace_ref(match):
        abs_col, col_ltr, row_part = match.group(1), match.group(2), match.group(3)
        old_idx = column_index_from_string(col_ltr)
        new_idx = map_col_after_inserts(old_idx, insert_positions)
        return f"{abs_col}{get_column_letter(new_idx)}{row_part}"

    for i in range(0, len(parts), 2):
        parts[i] = cell_ref_pattern.sub(replace_ref, parts[i])
    return "".join(parts)


def shift_all_formulas_in_sheet(ws, insert_positions, max_row=None, max_col=None):
    """Menggeser seluruh rumus yang sudah ada di dalam satu sheet."""
    r_limit = max_row or ws.max_row
    c_limit = max_col or ws.max_column
    for r in range(1, r_limit + 1):
        for c in range(1, c_limit + 1):
            val = ws.cell(r, c).value
            if isinstance(val, str) and val.startswith("="):
                ws.cell(r, c).value = shift_formula_columns(val, insert_positions)


def shift_formula_rows(formula, row_offset):
    """Menggeser nomor baris di dalam rumus Excel agar mengikuti baris tujuan (berurutan)."""
    if not isinstance(formula, str) or not formula.startswith("=") or row_offset == 0:
        return formula

    parts = re.split(r'(".*?")', formula)
    cell_ref_pattern = re.compile(r'(?<![A-Za-z0-9_])(\$?[A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_])')

    def replace_ref(match):
        col_part, abs_row, row_num = match.group(1), match.group(2), int(match.group(3))
        new_row = max(1, row_num + row_offset)
        return f"{col_part}{abs_row}{new_row}"

    for i in range(0, len(parts), 2):
        parts[i] = cell_ref_pattern.sub(replace_ref, parts[i])
    return "".join(parts)


def is_yellow_fill(cell):
    """Mendeteksi apakah sel memiliki background kuning."""
    if not cell.fill or cell.fill.fill_type not in ("solid", "lightGray", "mediumGray", "darkGray"):
        return False
    color = cell.fill.start_color
    if not color or color.type != "rgb" or not color.rgb:
        return False
    rgb = str(color.rgb).upper()[-6:]
    return rgb in ("FFFF00", "FFF2CC", "FFE699", "FFE599", "FFD966", "FFFF99", "FFFFCC")


def find_last_yellow_row(ws, start_row):
    """Mencari baris paling bawah yang memiliki fill warna kuning di area footer."""
    last_y = None
    for r in range(start_row, ws.max_row + 1):
        for c in range(1, min(ws.max_column + 1, 35)):
            if is_yellow_fill(ws.cell(r, c)):
                last_y = r
                break
    return last_y


# ==========================================
# HELPER VALIDASI 7.2 & 7.3 (PENGELOMPOKAN & PENGURUTAN BARIS)
# ==========================================
def get_container_seq_rank(seq_val):
    """
    Validasi 7.3: Menentukan prioritas berdasarkan 'Container product sequence' (kolom Y).
    Nilai lebih kecil = posisi lebih atas.
    """
    if seq_val is None or str(seq_val).strip() == "":
        return 6
    s = str(seq_val).strip().lower()
    if "封尾" in s or "very near door" in s:
        return 1
    if "黄色" in s or "middle" in s:
        return 2
    if "橙色" in s or "orange" in s:
        return 3
    if "红色" in s or "deep inside" in s:
        return 5
    if "紫色" in s or "inside" in s:
        return 4
    return 6


def parse_no_urut_key(val):
    """Validasi 7.2 & 7.3: Mengubah nilai 'No Urut' (kolom AH) menjadi kunci urutan numerik/teks."""
    if val is None or str(val).strip() == "":
        return (1, 0, "")
    s = str(val).strip()
    try:
        return (0, float(s), s)
    except ValueError:
        return (0, 999999.0, s.upper())


def sort_sheet_data_rows(ws_target, data_start, data_end, cached_images):
    """
    Mengelompokkan dan mengurutkan baris data sesuai Validasi 7.2 & 7.3:
    1. Kelompokkan berdasarkan 'No Urut' (kolom AH). Baris kosong No Urut tetap berdiri sendiri.
    2. Di dalam setiap kelompok, baris dengan keterangan 'penggabungan ikut ini' di kolom AI
       ditempatkan pada posisi pertama sebagai baris utama.
    3. Urutkan per kelompok berdasarkan:
       - Barang SGS (kolom AD terisi di baris mana pun dalam kelompok) paling atas
       - Container Product Sequence (kolom Y) dari baris utama kelompok
       - No Urut terkecil hingga terbesar
    """
    if data_end < data_start:
        return cached_images

    effective_max_col = min(ws_target.max_column, 50)
    groups = {}
    group_order = []

    for r in range(data_start, data_end + 1):
        sgs_val = get_col_val_merged_safe(ws_target, r, "AD")
        seq_val = get_col_val_merged_safe(ws_target, r, "Y")
        no_urut_val = get_col_val_merged_safe(ws_target, r, "AH")
        ket_ai_val = get_col_val_merged_safe(ws_target, r, "AI")

        is_sgs = 0 if (sgs_val not in (None, "")) else 1
        is_primary = (
            isinstance(ket_ai_val, str)
            and "penggabungan ikut ini" in ket_ai_val.strip().lower()
        )
        no_urut_key = parse_no_urut_key(no_urut_val)

        if no_urut_val is not None and str(no_urut_val).strip() != "":
            g_id = ("no_urut", str(no_urut_val).strip())
        else:
            g_id = ("singleton", r)

        cells_data = []
        for c in range(1, effective_max_col + 1):
            cell = ws_target.cell(r, c)
            cells_data.append({
                "value": cell.value,
                "has_style": cell.has_style,
                "font": copy.copy(cell.font) if cell.has_style else None,
                "fill": copy.copy(cell.fill) if cell.has_style else None,
                "border": copy.copy(cell.border) if cell.has_style else None,
                "alignment": copy.copy(cell.alignment) if cell.has_style else None,
                "number_format": cell.number_format if cell.has_style else None,
                "protection": copy.copy(cell.protection) if cell.has_style else None,
            })

        row_height = ws_target.row_dimensions[r].height if r in ws_target.row_dimensions else None
        row_item = {
            "orig_row": r,
            "is_sgs": is_sgs,
            "is_primary": is_primary,
            "seq_val": seq_val,
            "no_urut_key": no_urut_key,
            "cells": cells_data,
            "height": row_height,
        }

        if g_id not in groups:
            groups[g_id] = []
            group_order.append(g_id)
        groups[g_id].append(row_item)

    sorted_groups = []
    for g_id in group_order:
        items = groups[g_id]
        # Tempatkan baris utama ('penggabungan ikut ini' di kolom AI) di posisi pertama kelompok
        items_sorted = sorted(items, key=lambda x: (0 if x["is_primary"] else 1, x["orig_row"]))
        anchor_row = items_sorted[0]

        group_has_sgs = 0 if any(x["is_sgs"] == 0 for x in items_sorted) else 1
        group_seq_rank = get_container_seq_rank(anchor_row["seq_val"])
        group_no_urut_key = anchor_row["no_urut_key"]
        group_orig_first = min(x["orig_row"] for x in items_sorted)

        sorted_groups.append({
            "sort_key": (group_has_sgs, group_seq_rank, group_no_urut_key, group_orig_first),
            "items": items_sorted,
        })

    sorted_groups.sort(key=lambda g: g["sort_key"])
    rows_sorted = [item for g in sorted_groups for item in g["items"]]

    row_map = {}
    for idx, item in enumerate(rows_sorted):
        dst_r = data_start + idx
        orig_r = item["orig_row"]
        row_map[orig_r] = dst_r
        row_offset = dst_r - orig_r

        if item["height"] is not None:
            ws_target.row_dimensions[dst_r].height = item["height"]

        for c_idx, cd in enumerate(item["cells"], start=1):
            dst_cell = ws_target.cell(dst_r, c_idx)
            val = cd["value"]
            if isinstance(val, str) and val.startswith("="):
                val = shift_formula_rows(val, row_offset)
            dst_cell.value = val
            if cd["has_style"]:
                dst_cell.font = cd["font"]
                dst_cell.fill = cd["fill"]
                dst_cell.border = cd["border"]
                dst_cell.alignment = cd["alignment"]
                dst_cell.number_format = cd["number_format"]
                dst_cell.protection = cd["protection"]

    new_images = []
    for img_info in cached_images:
        anchor = copy.deepcopy(img_info["anchor"])
        if hasattr(anchor, "_from"):
            src_row_1 = anchor._from.row + 1
            if src_row_1 in row_map:
                row_offset = row_map[src_row_1] - src_row_1
                if isinstance(anchor, OneCellAnchor):
                    anchor._from.row += row_offset
                elif isinstance(anchor, TwoCellAnchor):
                    anchor._from.row += row_offset
                    anchor.to.row += row_offset
        new_images.append({
            "bytes": img_info["bytes"],
            "width": img_info["width"],
            "height": img_info["height"],
            "anchor": anchor,
        })
    return new_images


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
    container_total_vals = []
    suffixes = []
    copied_other_count = 0

    for suffix, _, f in file_items:
        raw_bytes = f.getvalue()
        wb_src = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=False)
        wb_val = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
        suffixes.append(suffix)

        for s_name in wb_src.sheetnames:
            ws_src = wb_src[s_name]
            ws_val = wb_val[s_name]
            cached_images = extract_images_data(ws_src)
            base_clean = s_name.strip()

            new_name = make_unique_sheet_name(f"{base_clean}{suffix}", wb_out.sheetnames)
            ws_copy = wb_out.create_sheet(title=new_name)
            copy_sheet_exact(ws_src, ws_copy, cached_images)

            if base_clean.upper() == TARGET_MERGE_SHEET.upper():
                sheets_to_merge.append((f.name, suffix, base_clean, ws_src, cached_images))
                t_row_c = find_total_row(ws_src)
                if t_row_c:
                    row_vals = {}
                    for c in range(1, ws_src.max_column + 1):
                        f_val = ws_src.cell(t_row_c, c).value
                        is_sum_col = (
                            isinstance(f_val, str) and f_val.strip().upper().startswith("=SUM(")
                        ) or isinstance(f_val, (int, float))
                        if is_sum_col:
                            v_cached = ws_val.cell(t_row_c, c).value
                            if isinstance(v_cached, (int, float)):
                                row_vals[c] = (v_cached, ws_src.cell(t_row_c, c).number_format)
                    container_total_vals.append(row_vals)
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
            if all(ws_src.cell(r, c).value in (None, "") for c in range(1, ws_src.max_column + 1)):
                continue
            row_map[r] = dst_row
            if r in ws_src.row_dimensions:
                ws_ab.row_dimensions[dst_row].height = ws_src.row_dimensions[r].height
            row_offset = dst_row - r
            for c in range(1, ws_src.max_column + 1):
                dst_cell = ws_ab.cell(dst_row, c)
                copy_cell_exact(ws_src.cell(r, c), dst_cell)
                if isinstance(dst_cell.value, str) and dst_cell.value.startswith("="):
                    dst_cell.value = shift_formula_rows(dst_cell.value, row_offset)
            dst_row += 1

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

    last_y = find_last_yellow_row(ws_ab, last_data_row + 1)
    insert_start_row = (last_y + 1) if last_y else (ws_ab.max_row + 1)
    bold_font = Font(bold=True)
    center_align = Alignment(horizontal="center", vertical="center")
    no_border = Border()

    sum_cols = set()
    cur_row = insert_start_row
    for row_vals in container_total_vals:
        for c_idx, (num_val, num_fmt) in row_vals.items():
            dst_cell = ws_ab.cell(cur_row, c_idx)
            dst_cell.value = num_val
            dst_cell.number_format = num_fmt
            dst_cell.alignment = copy.copy(center_align)
            dst_cell.border = copy.copy(no_border)
            sum_cols.add(c_idx)
        cur_row += 1

    last_container_row = cur_row - 1
    if last_container_row >= insert_start_row and sum_cols:
        total_row_idx = cur_row
        for c_idx in sorted(sum_cols):
            col_ltr = get_column_letter(c_idx)
            t_cell = ws_ab.cell(total_row_idx, c_idx)
            t_cell.value = f"=SUM({col_ltr}{insert_start_row}:{col_ltr}{last_container_row})"
            t_cell.font = copy.copy(bold_font)
            t_cell.alignment = copy.copy(center_align)
            t_cell.border = copy.copy(no_border)
            t_cell.number_format = ws_ab.cell(insert_start_row, c_idx).number_format

    wb_out.remove(default_ws)

    out_buf = io.BytesIO()
    wb_out.save(out_buf)
    out_buf.seek(0)
    return out_buf, combined_title, last_data_row - header_rows, total_images, "".join(suffixes), copied_other_count


# ==========================================
# TAHAP 2: MEMBUAT 2 SHEET (...RMB & ...RMB SIMPLE)
# SESUAI TEMPLATE FINAL & VALIDASI 7.2–7.3
# (PIPL货运专用ABC tetap murni penggabungan A-B-C)
# ==========================================
def build_two_rmb_sheets_workbook(gabung_bytes):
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
    t_row_src = find_data_total_row(ws_src)
    data_end_src = (t_row_src - 1) if t_row_src else ws_src.max_row
    border_end_row = t_row_src if t_row_src else data_end_src
    col_C_0 = 2

    # ------------------------------------------
    # SHEET 1: {src} RMB
    # ------------------------------------------
    ws_rmb = wb.create_sheet(title=rmb_name)
    copy_sheet_exact(ws_src, ws_rmb, cached_images)
    sorted_images = sort_sheet_data_rows(ws_rmb, data_start, data_end_src, cached_images)
    ws_rmb._images = [build_image_from_cache(im, row_offset=0, col_offset=0) for im in sorted_images]

    # Ambil row_meta dari ws_rmb yang SUDAH diurutkan
    row_meta = {}
    for r in range(data_start, data_end_src + 1):
        val_z = get_col_val_merged_safe(ws_rmb, r, "Z")    # Simple Doc
        val_aa = get_col_val_merged_safe(ws_rmb, r, "AA")  # Material
        val_ae = get_col_val_merged_safe(ws_rmb, r, "AE")  # HS CODE
        val_af = get_col_val_merged_safe(ws_rmb, r, "AF")  # Price
        val_ad = get_col_val_merged_safe(ws_rmb, r, "AD")  # Simple Doc SGS / VO
        has_af_price = is_numeric_price(val_af)
        row_meta[r] = {
            "nama_simple": val_z if val_z not in (None, "") else "",
            "material": val_aa,
            "has_af_price": has_af_price,
            "af_price": val_af,
            "hs_code": val_ae,
            "vo_sgs": val_ad,
        }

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
        for r in range(1, border_end_row + 1):
            c = ws_rmb.cell(r, col_idx)
            c.border = copy.copy(all_border)
            c.alignment = copy.copy(center_middle_wrap)

    rmb_insert_positions = [pos for pos, _ in insert_rmb]
    shift_all_formulas_in_sheet(ws_rmb, rmb_insert_positions)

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
            ws_rmb.cell(r, c_V).value = f"=ROUND(T{r}*47.5%,2)"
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
    for img_info in sorted_images:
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
    sorted_images_smp = sort_sheet_data_rows(ws_smp, data_start, data_end_src, cached_images)
    ws_smp._images = [build_image_from_cache(im, row_offset=0, col_offset=0) for im in sorted_images_smp]

    insert_simple = [
        (10, "Material"),          # J
        (11, "HS Code"),           # K
        (21, "Total Qty"),         # U
        (22, "Real Price"),        # V
        (25, "Price RMB"),         # Y
        (26, "Total Amount RMB"),  # Z
        (27, "Marks&No"),          # AA
        (33, "Picture"),           # AG
        (34, "Nomor VO SGS"),      # AH
    ]
    for col_idx, header_title in insert_simple:
        ws_smp.insert_cols(col_idx)
        ws_smp.cell(2, col_idx).value = header_title
        ws_smp.column_dimensions[get_column_letter(col_idx)].width = 16
        for r in range(1, border_end_row + 1):
            c = ws_smp.cell(r, col_idx)
            c.border = copy.copy(all_border)
            c.alignment = copy.copy(center_middle_wrap)

    smp_insert_positions = [pos for pos, _ in insert_simple]
    shift_all_formulas_in_sheet(ws_smp, smp_insert_positions)

    black_header_cols = ["A", "B", "C", "D", "F", "J", "K", "U", "Y", "Z", "AA", "AG"]
    for col_ltr in black_header_cols:
        c_idx = column_index_from_string(col_ltr)
        for hr in (1, 2):
            cell = ws_smp.cell(hr, c_idx)
            cell.fill = copy.copy(header_black_fill)
            cell.font = copy.copy(header_white_font)
            cell.border = copy.copy(all_border)
            cell.alignment = copy.copy(center_middle_wrap)

    s_C = column_index_from_string("C")
    s_D = column_index_from_string("D")
    s_E = column_index_from_string("E")
    s_F = column_index_from_string("F")
    s_G = column_index_from_string("G")
    s_H = column_index_from_string("H")
    s_I = column_index_from_string("I")
    s_J = column_index_from_string("J")
    s_K = column_index_from_string("K")
    s_U = column_index_from_string("U")
    s_V = column_index_from_string("V")
    s_Y = column_index_from_string("Y")
    s_Z = column_index_from_string("Z")
    s_AA = column_index_from_string("AA")
    s_AG = column_index_from_string("AG")
    s_AH = column_index_from_string("AH")

    vo_filled = 0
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

        # V (Real Price): ambil dari kolom W (price rmb) pada sheet RMB SIMPLE
        ws_smp.cell(r, s_V).value = f"=W{r}"

        if m["has_af_price"]:
            ws_smp.cell(r, s_Y).value = m["af_price"]
        else:
            ws_smp.cell(r, s_Y).value = f"=ROUND(W{r}*47.5%,2)"
        ws_smp.cell(r, s_AA).value = f'=CONCATENATE(" COMSTAR ",A{r}," BOX NO ",B{r})'
        vo_am = get_col_val_merged_safe(ws_smp, r, "AM")
        if vo_am not in (None, ""):
            ws_smp.cell(r, s_AH).value = str(vo_am).strip()
            vo_filled += 1
        else:
            ws_smp.cell(r, s_AH).value = ""

    simple_conflicts = []
    merge_follow_f = [s_C, s_D, s_E, s_F, s_G, s_H, s_I, s_K, s_U, s_Y, s_Z]
    r = data_start
    while r <= data_end_src:
        nv = ws_smp.cell(r, s_F).value
        nv_str = str(nv).strip() if nv is not None else ""
        if not nv_str:
            ws_smp.cell(r, s_U).value = f"=T{r}"
            ws_smp.cell(r, s_Z).value = f"=Y{r}*T{r}"
            r += 1
            continue

        end_nv = r
        while end_nv + 1 <= data_end_src:
            nxt = ws_smp.cell(end_nv + 1, s_F).value
            if (str(nxt).strip() if nxt is not None else "") == nv_str:
                end_nv += 1
            else:
                break

        prices = {str(ws_smp.cell(rr, s_Y).value).strip() for rr in range(r, end_nv + 1)}
        if len(prices) > 1:
            simple_conflicts.append(f"[RMB SIMPLE] Baris {r}–{end_nv} ({nv_str}): harga berbeda {sorted(prices)}")

        sub_r = r
        while sub_r <= end_nv:
            sub_p = str(ws_smp.cell(sub_r, s_Y).value).strip()
            sub_end = sub_r
            while sub_end + 1 <= end_nv and str(ws_smp.cell(sub_end + 1, s_Y).value).strip() == sub_p:
                sub_end += 1

            if sub_end > sub_r:
                for col_m in merge_follow_f:
                    ws_smp.merge_cells(start_row=sub_r, start_column=col_m, end_row=sub_end, end_column=col_m)
                ws_smp.cell(sub_r, s_U).value = f"=SUM(T{sub_r}:T{sub_end})"
                ws_smp.cell(sub_r, s_Z).value = f"=Y{sub_r}*SUM(T{sub_r}:T{sub_end})"
            else:
                ws_smp.cell(sub_r, s_U).value = f"=SUM(T{sub_r}:T{sub_r})"
                ws_smp.cell(sub_r, s_Z).value = f"=Y{sub_r}*T{sub_r}"
            sub_r = sub_end + 1
        r = end_nv + 1

    # Merge vertikal Nomor VO SGS (AH) jika sama dan berurutan
    r = data_start
    while r <= data_end_src:
        vo_val = ws_smp.cell(r, s_AH).value
        vo_str = str(vo_val).strip() if vo_val is not None else ""
        if not vo_str:
            r += 1
            continue
        vo_end = r
        while vo_end + 1 <= data_end_src:
            nxt_vo = ws_smp.cell(vo_end + 1, s_AH).value
            if (str(nxt_vo).strip() if nxt_vo is not None else "") == vo_str:
                vo_end += 1
            else:
                break
        if vo_end > r:
            ws_smp.merge_cells(start_row=r, start_column=s_AH, end_row=vo_end, end_column=s_AH)
        r = vo_end + 1

    col_AG_0 = s_AG - 1
    pic_ag = 0
    for img_info in sorted_images_smp:
        if hasattr(img_info["anchor"], "_from") and img_info["anchor"]._from.col == col_C_0:
            ws_smp.add_image(build_image_from_cache(img_info, row_offset=0, col_offset=(col_AG_0 - col_C_0)))
            pic_ag += 1

    if t_row_src:
        ws_smp.cell(t_row_src, s_U).value = f"=SUM(U{data_start}:U{data_end_src})"
        ws_smp.cell(t_row_src, s_Z).value = f"=SUM(Z{data_start}:Z{data_end_src})"
        for c_idx in (s_U, s_Z):
            ws_smp.cell(t_row_src, c_idx).border = copy.copy(all_border)
            ws_smp.cell(t_row_src, c_idx).alignment = copy.copy(center_middle_wrap)

    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)

    stats = {
        "source_sheet": src_sheet_name,
        "rmb_sheet": rmb_name,
        "simple_sheet": simple_name,
        "data_rows": data_end_src - data_start + 1,
        "images_c": sum(1 for im in sorted_images_smp if hasattr(im["anchor"], "_from") and im["anchor"]._from.col == col_C_0),
        "images_ad": pic_ad,
        "images_ag": pic_ag,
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
    "2️⃣ Tahap 2: Sheet RMB & RMB SIMPLE (Template Final)"
])

with tab1:
    st.subheader("1️⃣ Penggabungan Khusus Sheet `PIPL货运专用`")
    st.write(
        "Walaupun file memiliki banyak sheet (`SUMMARY总表`, `stuff position打印清单`, `装柜位置`, "
        "`photo of red position+seal`, `pi`), **yang digabungkan hanya sheet `PIPL货运专用`**. "
        "Deteksi baris bawah otomatis membaca rumus **`=SUM(`** (meski tanpa teks 'TOTAL'), "
        "dan baris kosong otomatis dilewati agar data A → B → C menyambung rapat."
    )

    container_files = st.file_uploader(
        "Upload file container (.xlsx) — bisa 2 file (A, B) atau lebih (A, B, C, ...)",
        type=["xlsx"],
        accept_multiple_files=True,
        key="containers_v2"
    )
    default_out_name = build_output_filename(container_files)
    out_name_1 = st.text_input(
        "Nama File Output (otomatis dari file yang diupload, dipakai juga di Tahap 2, tanpa .xlsx)",
        value=default_out_name,
        key=f"out1_{default_out_name}"
    ).strip() or default_out_name or "OUTPUT"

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
    st.subheader("2️⃣ Proses 2 Sheet: `... RMB` & `... RMB SIMPLE` (Template Final)")
    st.write(
        "Pilih sumber file gabungan: bisa langsung dari **Tahap 1**, "
        "atau **upload manual** jika file hasil gabungan sudah diedit terlebih dahulu. "
        "Pengelompokan & pengurutan otomatis mengikuti **Validasi 7.2–7.3** "
        "(`No Urut` kolom `AH`, baris utama `'penggabungan ikut ini'` kolom `AI`, "
        "barang **SGS** paling atas, lalu `Container product sequence` kolom `Y`)."
    )

    sumber_t2 = st.radio(
        "Sumber File Gabungan:",
        ["Upload manual (.xlsx)", "Gunakan hasil Tahap 1 (otomatis)"],
        horizontal=True,
        key="sumber_t2_radio"
    )

    gabung_bytes = None
    gabung_name = None

    if sumber_t2 == "Gunakan hasil Tahap 1 (otomatis)":
        if "hasil_gabung_bytes" in st.session_state:
            gabung_bytes = st.session_state["hasil_gabung_bytes"]
            gabung_name = st.session_state["hasil_gabung_name"]
            st.info(f"File dari Tahap 1 siap diproses: **{gabung_name}**")
        else:
            st.warning("Belum ada hasil dari Tahap 1. Silakan jalankan **Tahap 1** dulu atau pilih **Upload manual (.xlsx)**.")
    else:
        up_gabung = st.file_uploader(
            "Upload file gabungan yang sudah diedit (.xlsx)",
            type=["xlsx"],
            key="up_gabung_t2"
        )
        if up_gabung:
            gabung_bytes = up_gabung.getvalue()
            gabung_name = up_gabung.name
            st.info(f"File manual siap diproses: **{gabung_name}**")

    if st.button("✨ Buat 2 Sheet (RMB & RMB SIMPLE)", type="primary", use_container_width=True):
        if not gabung_bytes:
            st.warning("File gabungan belum tersedia. Silakan upload manual atau jalankan Tahap 1 terlebih dahulu.")
        else:
            try:
                with st.spinner("Mengelompokkan & mengurutkan baris (Validasi 7.2–7.3) lalu membuat sheet RMB & RMB SIMPLE..."):
                    out_final, stats = build_two_rmb_sheets_workbook(gabung_bytes)

                st.success(
                    f"✅ 2 Sheet berhasil dibuat dari `{stats['source_sheet']}`:\n"
                    f"- **`{stats['rmb_sheet']}`** (Picture C: **{stats['images_c']}**, AD: **{stats['images_ad']}**)\n"
                    f"- **`{stats['simple_sheet']}`** (Picture C: **{stats['images_c']}**, AG: **{stats['images_ag']}** | VO SGS terisi: **{stats['vo_filled']}** baris)"
                )
                if stats["conflicts"]:
                    st.warning(
                        "⚠️ Ditemukan kelompok dengan **Nama Simple / Short name sama tetapi harga berbeda** "
                        "(merge dipisahkan otomatis per harga untuk konfirmasi):\n\n"
                        + "\n".join(f"- {c}" for c in stats["conflicts"])
                    )
                st.download_button(
                    label=f"⬇️ Download {gabung_name}",
                    data=out_final.getvalue(),
                    file_name=gabung_name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
            except Exception as e:
                st.error(f"Terjadi kesalahan pada Tahap 2: {e}")
                st.code(traceback.format_exc())
