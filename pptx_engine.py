import copy
import io
import math
import os
import re
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

# Viettel Networks palette
C_RED = RGBColor(0xEE, 0x00, 0x33)
C_DARK_RED = RGBColor(0xB8, 0x00, 0x26)
C_GREEN = RGBColor(0x1E, 0x7E, 0x34)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_BLACK = RGBColor(0x1A, 0x1A, 0x1A)
C_CREAM = RGBColor(0xFF, 0xF2, 0xCC)
C_SUBGRP = RGBColor(0xEE, 0xF2, 0xF7)
C_TOTAL = RGBColor(0xFC, 0xE4, 0xE8)
C_RATIO = RGBColor(0xF5, 0xF5, 0xF5)
C_ZEBRA = RGBColor(0xFA, 0xFA, 0xFA)
C_CUT_BG = RGBColor(0xFF, 0xF2, 0xF4)
C_BORDER = "D0D5DD"

FONT_BODY = "Sarabun"

MANG_NAMES = ["VT", "ML", "CĐBR", "CNTT", "IP", "TD", "CĐ", "HT"]


def _to_float(val: Any) -> Optional[float]:
    if val is None or val == "":
        return None
    if isinstance(val, (int, float)):
        return float(val)
    try:
        s = str(val).strip().replace(",", ".")
        return float(s)
    except ValueError:
        return None


def _clean_text(val: Any) -> str:
    if val is None or val == 0:
        return ""
    s = str(val).replace("\r\n", "\n").replace("\r", "\n").strip()
    if s == "0":
        return ""
    # Collapse excessive blank lines
    s = re.sub(r"\n{3,}", "\n\n", s)
    return s


def _detect_sheet_layout_from_top_rows(top_rows: List[Tuple]) -> Optional[Dict[str, Any]]:
    """Auto-detect header row, Mảng row, and PA1 / PA2 / Diff column starts across rows 1..8.
    Supports:
      - Any number of banner rows above the table (e.g. STT on Row 2 OR Row 3 OR Row 4)
      - With or without col C 'Mã DV' (VT starts at cols 4,16,28 OR cols 3,15,27)
    """
    for r_idx in range(len(top_rows) - 1):
        r_hdr = top_rows[r_idx]
        r_mng = top_rows[r_idx + 1]
        a_val = str(r_hdr[0] or "").strip().lower() if len(r_hdr) > 0 else ""
        b_val = str(r_hdr[1] or "").strip().lower() if len(r_hdr) > 1 else ""
        if "stt" not in a_val or ("nội dung" not in b_val and "noi dung" not in b_val):
            continue

        vt_cols = []
        for idx in range(2, len(r_mng) - 1):
            c_cur = str(r_mng[idx] or "").strip().upper()
            c_nxt = str(r_mng[idx + 1] or "").strip().upper()
            if c_cur == "VT" and c_nxt == "ML":
                vt_cols.append(idx + 1)  # 1-based column index

        if len(vt_cols) >= 3:
            hdr_row_1based = r_idx + 1
            return {
                "header_row": hdr_row_1based,
                "mang_row": hdr_row_1based + 1,
                "data_start_row": hdr_row_1based + 2,
                "pa1_vt": vt_cols[0],
                "pa2_vt": vt_cols[1],
                "diff_vt": vt_cols[2],
                "has_madv": vt_cols[0] >= 4,
            }
    return None


def list_compatible_sheets(excel_bytes: bytes) -> List[str]:
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=True, read_only=True)
    sheets = []
    for name in wb.sheetnames:
        ws = wb[name]
        top_rows = list(ws.iter_rows(min_row=1, max_row=8, max_col=42, values_only=True))
        if _detect_sheet_layout_from_top_rows(top_rows) is not None:
            sheets.append(name)
    wb.close()
    return sheets


def _classify_row(
    row_idx: int,
    data_start_row: int,
    stt: str,
    nd: str,
    ma_dv: str,
    has_madv: bool,
    has_any_text: bool,
) -> str:
    if row_idx == data_start_row or stt == "*" or nd.lower() == "tổng":
        return "total"
    if row_idx == data_start_row + 1 and "tỷ trọng" in nd.lower():
        return "ratio"
    if "tỷ trọng theo mảng" in nd.lower() or nd.lower() == "tỷ trọng":
        return "ratio"
    # Roman numeral level 1 (I, II, III, IV, V)
    if re.fullmatch(r"[IVX]+", stt):
        if (has_madv and ma_dv) or (not has_madv and has_any_text):
            return "lvl1_leaf"
        return "lvl1"
    if has_madv:
        if not ma_dv:
            return "lvl2"
        return "detail"
    # Masterlist 'Danh gia 2027' format (no Mã DV column):
    if re.fullmatch(r"\d+", stt) and not has_any_text:
        return "lvl2"
    return "detail"


def parse_sheet(excel_bytes: bytes, sheet_name: str) -> Dict[str, Any]:
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=True)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Không tìm thấy sheet '{sheet_name}' trong file Excel.")
    ws = wb[sheet_name]

    max_c = min(max(ws.max_column, 38), 45)
    top_rows = [
        tuple(ws.cell(r, c).value for c in range(1, max_c + 1))
        for r in range(1, min(9, ws.max_row + 1))
    ]
    layout = _detect_sheet_layout_from_top_rows(top_rows)
    if not layout:
        wb.close()
        raise ValueError(f"Sheet '{sheet_name}' không đúng cấu trúc 3 bảng PA1 / PA2 / Chênh lệch.")

    hdr_r = layout["header_row"]
    data_start = layout["data_start_row"]
    p1 = layout["pa1_vt"]
    p2 = layout["pa2_vt"]
    pd = layout["diff_vt"]
    has_madv = layout["has_madv"]

    # Detect year from header rows or sheet name
    hdr_year_src = f"{ws.cell(hdr_r, p1).value or ''} {ws.cell(max(1, hdr_r - 1), p1).value or ''} {sheet_name}"
    year_match = re.search(r"20\d{2}", hdr_year_src)
    detected_year = year_match.group(0) if year_match else "2027"

    # Extract market display name from sheet name (e.g. '4.STL' -> 'STL')
    market_name = re.sub(r"^\d+\.\s*", "", sheet_name).strip()

    rows: List[Dict[str, Any]] = []
    for r in range(data_start, ws.max_row + 1):
        stt = _clean_text(ws.cell(r, 1).value)
        nd = _clean_text(ws.cell(r, 2).value)
        ma_dv = _clean_text(ws.cell(r, 3).value) if has_madv else ""
        if not nd and not stt:
            continue

        pa1_nums = [_to_float(ws.cell(r, c).value) for c in range(p1, p1 + 9)]
        pa1_pct = _to_float(ws.cell(r, p1 + 9).value)
        pa1_t1 = _clean_text(ws.cell(r, p1 + 10).value)
        pa1_t2 = _clean_text(ws.cell(r, p1 + 11).value)

        pa2_nums = [_to_float(ws.cell(r, c).value) for c in range(p2, p2 + 9)]
        pa2_pct = _to_float(ws.cell(r, p2 + 9).value)
        pa2_t1 = _clean_text(ws.cell(r, p2 + 10).value)
        pa2_t2 = _clean_text(ws.cell(r, p2 + 11).value)

        diff_nums = [_to_float(ws.cell(r, c).value) for c in range(pd, pd + 9)]
        diff_t1 = _clean_text(ws.cell(r, pd + 9).value)
        diff_t2 = _clean_text(ws.cell(r, pd + 10).value)

        has_any_text = bool(pa1_t1 or pa1_t2 or pa2_t1 or pa2_t2 or diff_t1 or diff_t2)
        rtype = _classify_row(r, data_start, stt, nd, ma_dv, has_madv, has_any_text)
        if rtype == "total":
            if pa1_pct is None or pa1_pct == 0:
                pa1_pct = 1.0
            if pa2_pct is None or pa2_pct == 0:
                pa2_pct = 1.0

        rows.append({
            "row_idx": r,
            "stt": stt,
            "nd": nd,
            "ma_dv": ma_dv,
            "rtype": rtype,
            "pa1": {"nums": pa1_nums, "pct": pa1_pct, "t1": pa1_t1, "t2": pa1_t2},
            "pa2": {"nums": pa2_nums, "pct": pa2_pct, "t1": pa2_t1, "t2": pa2_t2},
            "diff": {"nums": diff_nums, "pct": None, "t1": diff_t1, "t2": diff_t2},
        })

    wb.close()

    # Summary KPIs from Row 4 (total)
    total_row = next((x for x in rows if x["rtype"] == "total"), None)
    pa1_total = (total_row["pa1"]["nums"][8] or 0.0) if total_row else 0.0
    pa2_total = (total_row["pa2"]["nums"][8] or 0.0) if total_row else 0.0
    diff_total = (total_row["diff"]["nums"][8] or (pa2_total - pa1_total)) if total_row else 0.0
    cut_pct = (diff_total / pa1_total * 100.0) if pa1_total else 0.0

    return {
        "sheet_name": sheet_name,
        "market_name": market_name,
        "year": detected_year,
        "summary": {
            "pa1_total": round(pa1_total, 2),
            "pa2_total": round(pa2_total, 2),
            "diff_total": round(diff_total, 2),
            "cut_pct": round(cut_pct, 1),
            "row_count": len(rows),
        },
        "rows": rows,
    }


def _row_has_data(row: Dict[str, Any], mode: str, hide_zeros: bool, hide_uncut_in_diff: bool) -> bool:
    rtype = row["rtype"]
    if rtype in ("total", "ratio"):
        # For diff table, hide ratio row by default unless needed
        return not (mode == "diff" and rtype == "ratio")

    if not hide_zeros and not (mode == "diff" and hide_uncut_in_diff):
        return True

    block = row[mode]
    total_val = block["nums"][8]
    any_num = any(v is not None and abs(v) >= 0.005 for v in block["nums"])
    has_text = bool(block["t1"] or block["t2"])

    if mode == "diff":
        if hide_uncut_in_diff:
            return any_num or has_text
        return True

    # For pa1 / pa2: hide detail rows with all zeros and no text
    if rtype in ("detail", "lvl1_leaf"):
        if hide_zeros:
            # In PA2, keep a row if PA2 has numbers/text OR if it's a cut-to-zero item that had PA1 > 0?
            # Cleaner: hide rows where PA1=0 AND PA2=0 (truly unused service rows like PMN, AN, KT, PCTT)
            pa1_any = any(v is not None and abs(v) >= 0.005 for v in row["pa1"]["nums"])
            pa2_any = any(v is not None and abs(v) >= 0.005 for v in row["pa2"]["nums"])
            return any_num or has_text or (mode == "pa2" and pa1_any and pa2_any)
        return True

    # Group headers (lvl1, lvl2) are kept if they have non-zero total or will be pruned if empty
    return any_num or (total_val is not None and abs(total_val) >= 0.005)


def _estimate_row_height_in(
    row: Dict[str, Any],
    mode: str,
    font_size: float,
    line_spacing: float = 1.0,
) -> float:
    """Estimate rendered PowerPoint table row height in inches (calibrated to Sarabun)."""
    rtype = row["rtype"]
    ls = max(0.75, min(2.0, float(line_spacing)))
    line_h = (font_size * 1.28 * ls) / 72.0
    if rtype in ("total", "ratio", "lvl1", "lvl2"):
        nd_lines = max(1, math.ceil(len(row["nd"]) / (24 * (7.5 / font_size))))
        return max(0.24, nd_lines * line_h + 0.06)

    block = row[mode]
    # Calibrated to Sarabun in PowerPoint: ~21.5 chars/inch at 7.5pt
    c1_cpl = int((3.21 if mode == "diff" else 3.22) * 21.5 * (7.5 / font_size))
    c2_cpl = int((3.72 if mode == "diff" else 3.22) * 21.5 * (7.5 / font_size))
    nd_cpl = int(1.26 * 20.0 * (7.5 / font_size))

    def count_lines(txt: str, cpl: int) -> int:
        if not txt:
            return 1
        total = 0
        for para in txt.split("\n"):
            p = para.strip()
            total += max(1, math.ceil(len(p) / max(12, cpl)))
        return total

    lines = max(
        count_lines(row["nd"], nd_cpl),
        count_lines(block["t1"], c1_cpl),
        count_lines(block["t2"], c2_cpl),
    )
    return max(0.26, lines * line_h + 0.08)


def paginate_rows(
    rows: List[Dict[str, Any]],
    mode: str,
    font_size: float = 7.5,
    hide_zeros: bool = True,
    hide_uncut_in_diff: bool = True,
    max_body_height_in: float = 5.65,
    line_spacing: float = 1.0,
) -> List[List[Dict[str, Any]]]:
    """Filter rows and split into balanced slide chunks without orphaning group headers."""
    filtered = [r for r in rows if _row_has_data(r, mode, hide_zeros, hide_uncut_in_diff)]
    if not filtered:
        return []

    pages: List[List[Dict[str, Any]]] = []
    current: List[Dict[str, Any]] = []
    cur_h = 0.0

    i = 0
    while i < len(filtered):
        row = filtered[i]
        rh = _estimate_row_height_in(row, mode, font_size, line_spacing)

        # If this is a group header (lvl1 or lvl2), ensure it stays with at least the next row
        lookahead_h = rh
        if row["rtype"] in ("lvl1", "lvl2") and i + 1 < len(filtered):
            lookahead_h += _estimate_row_height_in(filtered[i + 1], mode, font_size, line_spacing)
            if filtered[i + 1]["rtype"] == "lvl2" and i + 2 < len(filtered):
                lookahead_h += _estimate_row_height_in(filtered[i + 2], mode, font_size, line_spacing)

        if current and (cur_h + lookahead_h > max_body_height_in):
            pages.append(current)
            current = [row]
            cur_h = rh
        else:
            current.append(row)
            cur_h += rh
        i += 1

    if current:
        pages.append(current)

    # Avoid leaving 1 tiny trailing row (like IV. Ví điện tử) alone on the last slide
    if len(pages) >= 2 and len(pages[-1]) == 1:
        last_h = _estimate_row_height_in(pages[-1][0], mode, font_size, line_spacing)
        prev_h = sum(_estimate_row_height_in(r, mode, font_size, line_spacing) for r in pages[-2])
        if last_h <= 0.45 and (prev_h + last_h) <= (max_body_height_in + 0.35):
            pages[-2].extend(pages[-1])
            pages.pop()

    return pages


def _set_cell_border(cell, color: str = C_BORDER, sz: str = "4"):
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        ln = tcPr.find(f"{{http://schemas.openxmlformats.org/drawingml/2006/main}}{edge}")
        if ln is not None:
            tcPr.remove(ln)
        ln = OxmlElement(f"a:{edge}")
        ln.set("w", str(int(sz) * 1588))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solidFill = OxmlElement("a:solidFill")
        srgbClr = OxmlElement("a:srgbClr")
        srgbClr.set("val", color)
        solidFill.append(srgbClr)
        ln.append(solidFill)
        tcPr.append(ln)


def _style_cell(
    cell,
    text: str,
    font_size: float = 7.5,
    bold: bool = False,
    color: RGBColor = C_BLACK,
    fill: Optional[RGBColor] = None,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.MIDDLE,
    line_spacing: float = 1.0,
):
    cell.vertical_anchor = valign
    cell.margin_left = Inches(0.03)
    cell.margin_right = Inches(0.03)
    cell.margin_top = Inches(0.02)
    cell.margin_bottom = Inches(0.02)
    _set_cell_border(cell)
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    else:
        cell.fill.background()

    tf = cell.text_frame
    tf.word_wrap = True
    tf.clear()
    lines = str(text).split("\n")
    para_gap = 0.5 if line_spacing < 1.0 else 1.0
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_before = Pt(0)
        p.space_after = Pt(para_gap if idx < len(lines) - 1 else 0)
        run = p.add_run()
        run.text = line
        run.font.name = FONT_BODY
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.color.rgb = color


def _fmt_num(val: Optional[float], is_diff: bool = False, is_pct: bool = False) -> str:
    if val is None:
        return "-"
    threshold = 0.0005 if is_pct else 0.005
    if abs(val) < threshold:
        return "-"
    if is_pct:
        return f"{val * 100:.1f}%"
    if is_diff:
        return f"{val:+.2f}"
    return f"{val:.2f}"


def _clone_template_slide(prs: Presentation, src_slide_idx: int):
    """Clone a template slide inside the same Presentation preserving pictures, textboxes, and theme."""
    src_slide = prs.slides[src_slide_idx]
    new_slide = prs.slides.add_slide(src_slide.slide_layout)

    # Remove default placeholders on blank slide if any overlap with copied ones
    for sh in list(new_slide.shapes):
        sp = sh._element
        sp.getparent().remove(sp)

    for sh in src_slide.shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
            new_slide.shapes.add_picture(
                io.BytesIO(sh.image.blob),
                sh.left,
                sh.top,
                sh.width,
                sh.height,
            )
        else:
            new_el = copy.deepcopy(sh._element)
            new_slide.shapes._spTree.append(new_el)

    return new_slide


def _update_template_header(slide, title_text: str, year_text: str, page_num: int):
    """Update TextBox 1 (title), object 5 (year), and Slide Number Placeholder on cloned template slide."""
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        name_l = sh.name.lower()
        if "textbox 1" in name_l or ("chi tiết" in sh.text_frame.text.lower()):
            p = sh.text_frame.paragraphs[0]
            if p.runs:
                p.runs[0].text = title_text
                # Adjust font size slightly if title is long so it never hits the year box
                if len(title_text) > 42:
                    p.runs[0].font.size = Pt(18)
                for extra_r in p.runs[1:]:
                    extra_r.text = ""
            else:
                p.text = title_text
        elif "object 5" in name_l or re.fullmatch(r"20\d{2}", sh.text_frame.text.strip()):
            p = sh.text_frame.paragraphs[0]
            if p.runs:
                p.runs[0].text = str(year_text)
                for extra_r in p.runs[1:]:
                    extra_r.text = ""
            else:
                p.text = str(year_text)
        elif "slide number" in name_l:
            p = sh.text_frame.paragraphs[0]
            if p.runs:
                p.runs[0].text = str(page_num)
            else:
                p.text = str(page_num)


def _delete_slide(prs: Presentation, slide_idx: int):
    xml_slides = prs.slides._sldIdLst
    sldId = xml_slides[slide_idx]
    rId = sldId.rId
    prs.part.drop_rel(rId)
    xml_slides.remove(sldId)


def _insert_table_on_slide(
    slide,
    page_rows: List[Dict[str, Any]],
    mode: str,
    year: str,
    font_size: float,
    highlight_cuts: bool,
    line_spacing: float = 1.0,
):
    is_diff = (mode == "diff")
    n_cols = 13 if is_diff else 14
    n_rows = 2 + len(page_rows)

    left = Inches(0.18)
    top = Inches(0.64)
    width = Inches(12.97)
    height = Inches(6.40)

    tbl_shape = slide.shapes.add_table(n_rows, n_cols, left, top, width, height)
    tbl = tbl_shape.table

    if is_diff:
        col_widths = [0.36, 1.28, 0.48, 0.48, 0.48, 0.48, 0.48, 0.48, 0.48, 0.48, 0.56, 3.21, 3.72]
    else:
        col_widths = [0.36, 1.28, 0.48, 0.48, 0.48, 0.48, 0.48, 0.48, 0.48, 0.48, 0.56, 0.49, 3.22, 3.22]
    for idx, w in enumerate(col_widths):
        tbl.columns[idx].width = Inches(w)

    tbl.rows[0].height = Inches(0.26)
    tbl.rows[1].height = Inches(0.24)

    # Header merges
    tbl.cell(0, 0).merge(tbl.cell(1, 0))
    if is_diff:
        tbl.cell(0, 2).merge(tbl.cell(0, 10))
        tbl.cell(0, 11).merge(tbl.cell(1, 11))
        tbl.cell(0, 12).merge(tbl.cell(1, 12))
    else:
        tbl.cell(0, 2).merge(tbl.cell(0, 11))
        tbl.cell(0, 12).merge(tbl.cell(1, 12))
        tbl.cell(0, 13).merge(tbl.cell(1, 13))

    h_num = {
        "pa1": f"{year} — Trước cắt giảm (triệu USD)",
        "pa2": f"{year} — Sau cắt giảm (triệu USD)",
        "diff": f"Chênh lệch {year} (triệu USD)",
    }[mode]

    hdr_fs = min(8.0, font_size + 0.5)
    _style_cell(tbl.cell(0, 0), "STT", hdr_fs, True, C_WHITE, C_RED, PP_ALIGN.CENTER)
    _style_cell(tbl.cell(0, 1), "Nội dung", hdr_fs, True, C_WHITE, C_RED, PP_ALIGN.CENTER)
    _style_cell(tbl.cell(1, 1), "Mảng", hdr_fs - 0.5, True, C_WHITE, C_RED, PP_ALIGN.CENTER)
    _style_cell(tbl.cell(0, 2), h_num, hdr_fs, True, C_WHITE, C_RED, PP_ALIGN.CENTER)

    sub_headers = MANG_NAMES + (["Tổng"] if is_diff else ["Tổng", "Tỷ trọng"])
    for idx, sh in enumerate(sub_headers):
        _style_cell(tbl.cell(1, 2 + idx), sh, hdr_fs - 0.5, True, C_WHITE, C_RED, PP_ALIGN.CENTER)

    if is_diff:
        _style_cell(tbl.cell(0, 11), "Nội dung cắt giảm", hdr_fs, True, C_WHITE, C_RED, PP_ALIGN.CENTER)
        _style_cell(tbl.cell(0, 12), "Ảnh hưởng, rủi ro", hdr_fs, True, C_WHITE, C_RED, PP_ALIGN.CENTER)
    else:
        _style_cell(tbl.cell(0, 12), "Tóm tắt đầu tư", hdr_fs, True, C_WHITE, C_RED, PP_ALIGN.CENTER)
        _style_cell(tbl.cell(0, 13), "Kết quả nổi bật", hdr_fs, True, C_WHITE, C_RED, PP_ALIGN.CENTER)

    detail_counter = 0
    for r_pos, row in enumerate(page_rows, start=2):
        rtype = row["rtype"]
        if rtype == "total":
            bg, is_bold = C_TOTAL, True
            tbl.rows[r_pos].height = Inches(0.25)
        elif rtype == "ratio":
            bg, is_bold = C_RATIO, True
            tbl.rows[r_pos].height = Inches(0.23)
        elif rtype in ("lvl1", "lvl1_leaf"):
            bg, is_bold = C_CREAM, True
            tbl.rows[r_pos].height = Inches(0.26)
        elif rtype == "lvl2":
            bg, is_bold = C_SUBGRP, True
            tbl.rows[r_pos].height = Inches(0.24)
        else:
            bg = C_WHITE if detail_counter % 2 == 0 else C_ZEBRA
            is_bold = False
            detail_counter += 1
            tbl.rows[r_pos].height = Inches(0.32)

        _style_cell(tbl.cell(r_pos, 0), row["stt"], font_size, is_bold, C_BLACK, bg, PP_ALIGN.CENTER)
        _style_cell(tbl.cell(r_pos, 1), row["nd"], font_size, is_bold, C_BLACK, bg, PP_ALIGN.LEFT)

        block = row[mode]
        nums = block["nums"]
        for idx, val in enumerate(nums):
            is_total_col = (idx == 8)
            cell_bg = bg
            cell_color = C_BLACK
            cell_bold = is_bold or is_total_col

            if rtype == "ratio":
                txt = _fmt_num(val, is_pct=True)
            elif is_diff:
                txt = _fmt_num(val, is_diff=True)
                if val is not None:
                    if val < -0.005:
                        cell_color = C_DARK_RED
                    elif val > 0.005:
                        cell_color = C_GREEN
            else:
                txt = _fmt_num(val)
                if mode == "pa2" and highlight_cuts and rtype in ("detail", "lvl1_leaf"):
                    v1 = row["pa1"]["nums"][idx] or 0.0
                    v2 = val or 0.0
                    if v2 < v1 - 0.005:
                        cell_bg = C_CUT_BG
                        if is_total_col:
                            cell_color = C_DARK_RED
                    elif v2 > v1 + 0.005:
                        cell_color = C_GREEN
                if rtype == "total" and is_total_col:
                    cell_color = C_RED

            _style_cell(tbl.cell(r_pos, 2 + idx), txt, font_size, cell_bold, cell_color, cell_bg, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)

        if not is_diff:
            pct_txt = "" if rtype == "ratio" else _fmt_num(block["pct"], is_pct=True)
            _style_cell(tbl.cell(r_pos, 11), pct_txt, font_size, is_bold, C_BLACK, bg, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)

        c1, c2 = (11, 12) if is_diff else (12, 13)
        _style_cell(tbl.cell(r_pos, c1), block["t1"], font_size, False, C_BLACK, bg, PP_ALIGN.LEFT, MSO_ANCHOR.TOP, line_spacing)
        _style_cell(tbl.cell(r_pos, c2), block["t2"], font_size, False, C_BLACK, bg, PP_ALIGN.LEFT, MSO_ANCHOR.TOP, line_spacing)


def generate_pptx_from_parsed(
    template_bytes: bytes,
    parsed_sheets: List[Dict[str, Any]],
    sections: List[str],
    year: str = "2027",
    font_size: float = 7.5,
    hide_zeros: bool = True,
    hide_uncut_in_diff: bool = True,
    highlight_cuts: bool = True,
    include_market_in_title: bool = True,
    text_overrides: Optional[Dict[str, Dict[str, str]]] = None,
    line_spacing: float = 1.0,
) -> Tuple[bytes, int]:
    """
    Generate PPTX by cloning Slide 1 / Slide 2 of Template cat giam.pptx and pasting styled tables.
    sections: ordered list containing any of ['pa1', 'pa2', 'diff']
    text_overrides: { "sheet::row_idx::mode": {"t1": "...", "t2": "..."} }
    """
    prs = Presentation(io.BytesIO(template_bytes))
    orig_count = len(prs.slides)
    if orig_count < 1:
        raise ValueError("File template PPTX không có slide nào.")

    tpl_idx_invest = 0
    tpl_idx_risk = 1 if orig_count >= 2 else 0

    page_num = 0
    overrides = text_overrides or {}

    for sheet_data in parsed_sheets:
        sname = sheet_data["sheet_name"]
        mname = sheet_data["market_name"]
        rows = copy.deepcopy(sheet_data["rows"])

        # Apply any inline edits from web UI
        for row in rows:
            for m in ("pa1", "pa2", "diff"):
                key = f"{sname}::{row['row_idx']}::{m}"
                if key in overrides:
                    if "t1" in overrides[key]:
                        row[m]["t1"] = overrides[key]["t1"]
                    if "t2" in overrides[key]:
                        row[m]["t2"] = overrides[key]["t2"]

        for mode in sections:
            pages = paginate_rows(
                rows,
                mode=mode,
                font_size=font_size,
                hide_zeros=hide_zeros,
                hide_uncut_in_diff=hide_uncut_in_diff,
                line_spacing=line_spacing,
            )
            total_pages = len(pages)
            for p_idx, page_rows in enumerate(pages, start=1):
                page_num += 1
                src_idx = tpl_idx_risk if mode == "diff" else tpl_idx_invest
                slide = _clone_template_slide(prs, src_idx)

                base_title = {
                    "pa1": "CHI TIẾT ĐẦU TƯ – TRƯỚC CẮT GIẢM",
                    "pa2": "CHI TIẾT ĐẦU TƯ – PHƯƠNG ÁN CẮT GIẢM",
                    "diff": "CHI TIẾT CẮT GIẢM – ẢNH HƯỞNG, RỦI RO",
                }[mode]
                suffix_parts = []
                if include_market_in_title and mname:
                    suffix_parts.append(mname)
                if total_pages > 1:
                    suffix_parts.append(f"{p_idx}/{total_pages}")
                full_title = f"{base_title} ({' - '.join(suffix_parts)})" if suffix_parts else base_title

                _update_template_header(slide, full_title, year, page_num)
                _insert_table_on_slide(slide, page_rows, mode, year, font_size, highlight_cuts, line_spacing)

    # Remove original blank template slides (always at index 0..orig_count-1)
    for _ in range(orig_count):
        _delete_slide(prs, 0)

    out = io.BytesIO()
    prs.save(out)
    return out.getvalue(), page_num
