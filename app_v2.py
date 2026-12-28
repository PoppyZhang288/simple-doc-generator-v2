def get_container_seq_rank(seq_val):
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
    if val is None or str(val).strip() == "":
        return (1, 0, "")
    s = str(val).strip()
    try:
        return (0, float(s), s)
    except ValueError:
        return (0, 999999.0, s.upper())


def sort_sheet_data_rows(ws_src, data_start, data_end, cached_images):
    if data_end < data_start:
        return cached_images
    effective_max_col = min(ws_src.max_column, 50)
    rows_snapshot = []
    for r in range(data_start, data_end + 1):
        sgs_val = get_col_val_merged_safe(ws_src, r, "AD")
        seq_val = get_col_val_merged_safe(ws_src, r, "Y")
        no_urut_val = get_col_val_merged_safe(ws_src, r, "AH")
        is_sgs = 0 if (sgs_val not in (None, "")) else 1
        seq_rank = get_container_seq_rank(seq_val)
        no_urut_key = parse_no_urut_key(no_urut_val)
        cells_data = []
        for c in range(1, effective_max_col + 1):
            cell = ws_src.cell(r, c)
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
        row_height = ws_src.row_dimensions[r].height if r in ws_src.row_dimensions else None
        rows_snapshot.append({
            "orig_row": r,
            "sort_key": (is_sgs, seq_rank, no_urut_key, r),
            "cells": cells_data,
            "height": row_height,
        })

    rows_sorted = sorted(rows_snapshot, key=lambda x: x["sort_key"])
    row_map = {}
    for idx, item in enumerate(rows_sorted):
        dst_r = data_start + idx
        orig_r = item["orig_row"]
        row_map[orig_r] = dst_r
        row_offset = dst_r - orig_r
        if item["height"] is not None:
            ws_src.row_dimensions[dst_r].height = item["height"]
        for c_idx, cd in enumerate(item["cells"], start=1):
            dst_cell = ws_src.cell(dst_r, c_idx)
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
