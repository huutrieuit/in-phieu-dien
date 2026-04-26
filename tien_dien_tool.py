#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import sys, io
if sys.stdout.encoding and sys.stdout.encoding.lower() not in ('utf-8', 'utf8'):
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
"""
Tool tự động tạo phiếu tiền điện từ file input Excel.

Cách dùng:
    python tien_dien_tool.py <input_file> [output_folder]

Ví dụ:
    python tien_dien_tool.py "D:/YVTN/Anh Tien/2026/03.2026/input/thang 3 2026.xlsx"
"""

import os
import re
from math import ceil
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break

# ─── Styles ────────────────────────────────────────────────────────────────

TNR = "Times New Roman"

def font(size=11, bold=False, color="FF000000", name=TNR):
    return Font(name=name, size=size, bold=bold, color=color)

def align(h="left", v="center", wrap=True):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def bdr(left=None, right=None, top=None, bottom=None):
    return Border(
        left=Side(style=left) if left else Side(),
        right=Side(style=right) if right else Side(),
        top=Side(style=top) if top else Side(),
        bottom=Side(style=bottom) if bottom else Side(),
    )

THIN  = bdr("thin",   "thin",   "thin",   "thin")
HEADER_BDR = bdr("thin", "thin", "medium", "medium")

# ─── Vietnamese number-to-text ─────────────────────────────────────────────

def so_sang_chu(so):
    """Chuyển số nguyên thành chữ tiếng Việt (dùng cho Bằng chữ)."""
    if so is None:
        return ""
    so = int(round(float(so)))
    if so == 0:
        return "Không đồng"

    dv = ["", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín"]

    def read_group(n):
        if n == 0:
            return ""
        h, t, u = n // 100, (n % 100) // 10, n % 10
        parts = []
        if h:
            parts.append(f"{dv[h]} trăm")
        if t == 0:
            if u:
                parts.append(("lẻ " if h else "") + dv[u])
        elif t == 1:
            s = "mười" + (" lăm" if u == 5 else f" {dv[u]}" if u else "")
            parts.append(s)
        else:
            s = f"{dv[t]} mươi"
            if u == 1:   s += " mốt"
            elif u == 5: s += " lăm"
            elif u:      s += f" {dv[u]}"
            parts.append(s)
        return " ".join(parts)

    ty    = so // 1_000_000_000
    trieu = (so % 1_000_000_000) // 1_000_000
    nghin = (so % 1_000_000) // 1_000
    units = so % 1_000

    groups, has_prev = [], False
    if ty:    groups.append(f"{read_group(ty)} tỷ");    has_prev = True
    if trieu: groups.append(f"{read_group(trieu)} triệu"); has_prev = True
    if nghin: groups.append(f"{read_group(nghin)} nghìn"); has_prev = True
    if units:
        groups.append(("lẻ " if has_prev and units < 100 else "") + read_group(units))

    text = " ".join(groups)
    return (text[0].upper() + text[1:]) if text else ""

# ─── Block layout constants ─────────────────────────────────────────────────

BLOCK_H = {          # row height for each offset within a 27-row block
    0: 22.5,   1: 15.0,   2: 7.5,    3: 45.0,   4: 21.95,
    5: 21.95,  6: 23.25,  7: 23.25,  8: 23.25,  9: 22.5,
    10: 22.5,  11: 22.5,  12: 23.25, 13: 24.0,  14: 45.0,
    15: 15.75, 16: 20.1,  17: 20.1,  18: 20.1,  19: 20.1,
    20: 20.1,  21: 20.1,  22: 20.1,  23: 20.1,  24: 20.1,
    25: 20.1,  26: 20.1,
}
BLOCK_SIZE     = 27
GAP_SIZE       = 5
STEP           = BLOCK_SIZE + GAP_SIZE   # 32 rows per pair
PHIEU_PER_SHEET = 100                    # 50 pairs × 2

# ─── Input reading ──────────────────────────────────────────────────────────

def parse_month_year(filename, title):
    text = os.path.basename(filename) + " " + (title or "")
    m = re.search(r'th[aá]ng\s*(\d{1,2})\s*(?:n[aă]m\s*)?(\d{4})', text, re.IGNORECASE)
    if m:
        return int(m.group(1)), int(m.group(2))
    raise ValueError(f"Không tìm được tháng/năm: {filename!r}")


def read_input(input_path):
    wb = openpyxl.load_workbook(input_path, data_only=True)
    ws = wb.active

    title = str(ws.cell(1, 1).value or "")
    month, year = parse_month_year(input_path, title)

    # Auto-detect data start: first row where col A is a positive integer (STT=1)
    data_start = 4  # fallback
    for r in range(1, 15):
        v = ws.cell(r, 1).value
        if isinstance(v, (int, float)) and int(v) == 1:
            data_start = r
            break

    records = []
    for row in ws.iter_rows(min_row=data_start, values_only=True):
        stt, ten, chu_cu, chu_moi, _, don_gia, _, phi, _ = (list(row) + [None] * 9)[:9]
        if ten is None:
            continue
        ten = str(ten).strip()
        # skip header rows and summary rows (e.g. "Tổng")
        if not ten or ten.upper() in ("TÊN", "TEN", "STT", "TỔNG", "TONG"):
            continue
        try:
            chu_cu  = int(chu_cu)  if chu_cu  is not None else None
            chu_moi = int(chu_moi) if chu_moi is not None else None
            don_gia = int(don_gia) if don_gia is not None else 4200
            phi     = int(phi)     if phi     is not None else 0
        except (ValueError, TypeError):
            chu_cu = chu_moi = None
            don_gia = 4200
            phi = 0
        records.append((ten, chu_cu, chu_moi, don_gia, phi))

    return month, year, records

# ─── Sheet: _all ────────────────────────────────────────────────────────────

def build_all_sheet(wb, sheet_name, month, year, records):
    ws = wb.create_sheet(sheet_name)

    # Title (row 1, merged B:I over 2 rows)
    ws.merge_cells("B1:I2")
    ws["B1"] = f"Tổng hợp tiền điện tháng {month:02d} năm {year}"
    ws["B1"].font = font(16, bold=True)
    ws["B1"].alignment = align("center")
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 10
    ws.row_dimensions[3].height = 6

    # Header (row 4)
    headers = ["STT", "TÊN", "CHỮ CŨ", "CHỮ MỚI", "TỔNG CHỮ",
               "ĐƠN GIÁ", "THÀNH TIỀN", "CHI PHÍ QUẢN LÝ", "TỔNG TIỀN"]
    for c, h in enumerate(headers, start=2):
        cell = ws.cell(4, c, h)
        cell.font  = font(12, bold=True)
        cell.alignment = align("center")
        cell.border = bdr("thin", "thin", "medium", "medium")
    ws.row_dimensions[4].height = 22

    # Data (row 5 onward)
    for i, (ten, chu_cu, chu_moi, don_gia, phi) in enumerate(records):
        r = i + 5
        ws.cell(r, 2, 1 if i == 0 else f"=B{r-1}+1").border = THIN
        ws.cell(r, 3, ten).border       = THIN
        ws.cell(r, 4, chu_cu).border    = THIN
        ws.cell(r, 5, chu_moi).border   = THIN
        ws.cell(r, 6, f"=E{r}-D{r}").border  = THIN
        ws.cell(r, 7, don_gia).border   = THIN
        ws.cell(r, 8, f"=F{r}*G{r}").border  = THIN
        ws.cell(r, 9,  phi if phi else None).border = THIN
        ws.cell(r, 10, f"=H{r}+I{r}").border = THIN
        ws.cell(r, 3).font = font(11)
        ws.row_dimensions[r].height = 16

    # Totals row
    tr = len(records) + 5
    ws.cell(tr, 3, "Tổng").font = font(12, bold=True)
    ws.cell(tr, 6, f"=SUM(F5:F{tr-1})").border = THIN
    ws.cell(tr, 8, f"=SUM(H5:H{tr-1})").border = THIN
    ws.cell(tr, 10, f"=SUM(J5:J{tr-1})").border = THIN

    # Column widths
    for c, w in {2:8, 3:30, 4:12, 5:12, 6:12, 7:10, 8:14, 9:16, 10:14}.items():
        ws.column_dimensions[get_column_letter(c)].width = w

    return ws

# ─── Sheet: _>0 ─────────────────────────────────────────────────────────────

def build_gt0_sheet(wb, sheet_name, month, year, records):
    ws = wb.create_sheet(sheet_name)

    ws.merge_cells("B1:K2")
    ws["B1"] = f"Tổng hợp tiền điện tháng {month:02d} năm {year}"
    ws["B1"].font = font(16, bold=True)
    ws["B1"].alignment = align("center")
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 10
    ws.row_dimensions[3].height = 6

    headers = ["STT", "TÊN", "CHỮ CŨ", "CHỮ MỚI", "TỔNG CHỮ",
               "ĐƠN GIÁ", "THÀNH TIỀN", "Lũ Lụt\nGiảm 50%", "CHI PHÍ QUẢN LÝ", "TỔNG TIỀN"]
    for c, h in enumerate(headers, start=2):
        cell = ws.cell(4, c, h)
        cell.font = font(12, bold=True)
        cell.alignment = align("center", wrap=True)
        cell.border = bdr("thin", "thin", "medium", "medium")
    ws.row_dimensions[4].height = 36

    filtered = [
        (ten, chu_cu, chu_moi, don_gia, phi)
        for ten, chu_cu, chu_moi, don_gia, phi in records
        if chu_cu is not None and chu_moi is not None and chu_moi > chu_cu
    ]

    for i, (ten, chu_cu, chu_moi, don_gia, phi) in enumerate(filtered):
        r = i + 5
        ws.cell(r, 2, i + 1).border  = THIN
        ws.cell(r, 3, ten).border    = THIN
        ws.cell(r, 4, chu_cu).border = THIN
        ws.cell(r, 5, chu_moi).border = THIN
        ws.cell(r, 6, f"=E{r}-D{r}").border = THIN
        ws.cell(r, 7, don_gia).border = THIN
        ws.cell(r, 8, f"=G{r}*F{r}").border = THIN
        ws.cell(r, 9, None).border   = THIN   # Lũ Lụt – để trống
        ws.cell(r, 10, phi if phi else None).border = THIN
        ws.cell(r, 11, f"=H{r}+J{r}").border = THIN
        ws.cell(r, 3).font = font(11)
        ws.row_dimensions[r].height = 16

    for c, w in {2:8, 3:30, 4:12, 5:12, 6:12, 7:10, 8:14, 9:12, 10:16, 11:14}.items():
        ws.column_dimensions[get_column_letter(c)].width = w

    last_data_row = len(filtered) + 4
    return ws, filtered, last_data_row

# ─── PHIẾU block renderer ───────────────────────────────────────────────────

def _phieu_block(ws, base, name_ref, lookup_ref, gt0_name,
                 last_row, title_text, total_value, is_right=False,
                 values=None):
    """
    Vẽ một phiếu tiền điện.
    is_right=False → cột A-F (1-6)
    is_right=True  → cột I-N (9-14)
    values=None    → VLOOKUP formula mode (file CÔNG THỨC)
    values=dict    → hard value mode (file PHIẾU IN), keys = vl_col integers + 'ten'
    """
    off = 8 if is_right else 0
    A, B, C, D, E, F = 1+off, 2+off, 3+off, 4+off, 5+off, 6+off
    r0 = base

    def vl(col_idx):
        return f"=VLOOKUP({lookup_ref},'{gt0_name}'!$C$5:$K${last_row},{col_idx},0)"

    def cv(col_idx):
        """Return hard value (print mode) or VLOOKUP formula (formula mode)."""
        if values is not None:
            return values[col_idx]
        return vl(col_idx)

    # Number formats differ between modes
    METER_FMT = '#,##0'                                # chỉ số điện (cũ/mới)
    KWH_FMT   = 'General' if values is not None else '#,##0'  # điện năng tiêu thụ
    MONEY_FMT = '#,##0_);[Red](#,##0)' if values is not None else '#,##0'  # tiền

    def set_row_h(rel):
        ws.row_dimensions[r0 + rel].height = BLOCK_H[rel]

    # ── Thiết lập chiều cao tất cả các hàng trong block ──────────────────
    for rel in range(BLOCK_SIZE):
        set_row_h(rel)

    # ── Hàm tiện ích: đảm bảo đường viền trái/phải khung ngoài ──────────
    def ensure_outer(row_abs):
        """Thêm medium border trái cột A và phải cột F cho hàng."""
        ca = ws.cell(row_abs, A)
        existing = ca.border
        ca.border = Border(
            left=Side(style="medium"),
            right=existing.right if existing.right.style else Side(),
            top=existing.top    if existing.top.style    else Side(),
            bottom=existing.bottom if existing.bottom.style else Side(),
        )
        cf = ws.cell(row_abs, F)
        existing = cf.border
        cf.border = Border(
            left=existing.left if existing.left.style else Side(),
            right=Side(style="medium"),
            top=existing.top    if existing.top.style    else Side(),
            bottom=existing.bottom if existing.bottom.style else Side(),
        )

    # ── Row 0: Tiêu đề ───────────────────────────────────────────────────
    ws.merge_cells(start_row=r0, start_column=A, end_row=r0, end_column=F)
    c = ws.cell(r0, A, title_text)
    c.font = font(18, bold=True)
    c.alignment = align("center")

    # ── Row 1: Đơn vị tính ───────────────────────────────────────────────
    c = ws.cell(r0+1, F, "Đơn vị tính: VNĐ")
    c.font = font(14)
    c.alignment = align("right")

    # ── Row 2: khoảng nhỏ ────────────────────────────────────────────────
    # (nothing here, outer borders added at end)

    # ── Rows 3-5: THÔNG TIN HỘ KD ────────────────────────────────────────
    ws.merge_cells(start_row=r0+3, start_column=A, end_row=r0+5, end_column=A)
    ws.cell(r0+3, A, "THÔNG TIN HỘ KD").font = font(14, bold=True)
    ws.cell(r0+3, A).alignment = align("center", wrap=True)
    ws.cell(r0+3, A).border = bdr(left="medium", right="thin", top="medium")
    ws.cell(r0+4, A).border = bdr(left="medium", right="thin")
    ws.cell(r0+5, A).border = bdr(left="medium", right="thin")

    for rel, label in [(3, "HỌ TÊN"), (4, "NGÀNH HÀNG"), (5, "QUẦY")]:
        top_s = "medium" if rel == 3 else "dotted"
        ws.merge_cells(start_row=r0+rel, start_column=B, end_row=r0+rel, end_column=D)
        ws.cell(r0+rel, B, label).font = font(14, bold=True)
        ws.cell(r0+rel, B).alignment = align("left")
        ws.cell(r0+rel, B).border = bdr(top=top_s, bottom="dotted")
        ws.cell(r0+rel, C).border = bdr(top=top_s, bottom="dotted")
        ws.cell(r0+rel, D).border = bdr(top=top_s, bottom="dotted")
        ws.cell(r0+rel, E, ":").font = font(14)
        ws.cell(r0+rel, E).alignment = align("center")
        ws.cell(r0+rel, E).border = bdr(top=top_s, bottom="dotted")
        val_f = ws.cell(r0+rel, F)
        if rel == 3:
            val_f.value = name_ref
            val_f.font  = font(30, bold=True)
        val_f.alignment = align("left", wrap=True)
        val_f.border = bdr(right="medium", top=top_s, bottom="dotted")

    # ── Rows 6-8: CHỈ SỐ ĐIỆN ────────────────────────────────────────────
    ws.merge_cells(start_row=r0+6, start_column=A, end_row=r0+8, end_column=A)
    ws.cell(r0+6, A, "CHỈ SỐ ĐIỆN").font = font(14, bold=True)
    ws.cell(r0+6, A).alignment = align("left", wrap=True)
    ws.cell(r0+6, A).border = bdr(left="medium", right="thin", top="thin", bottom="thin")
    ws.cell(r0+7, A).border = bdr(left="medium", right="thin")
    ws.cell(r0+8, A).border = bdr(left="medium", right="thin", bottom="thin")

    for rel, label, vl_col, top_s, bot_s in [
            (6, "Chỉ số cũ",        2, "thin",   "dotted"),
            (7, "Chỉ số mới",       3, "dotted",  "dotted"),
            (8, "Điện Năng tiêu thụ", 4, "dotted", "thin")]:
        ws.merge_cells(start_row=r0+rel, start_column=B, end_row=r0+rel, end_column=D)
        ws.cell(r0+rel, B, label).font = font(14)
        ws.cell(r0+rel, B).alignment = align("left")
        ws.cell(r0+rel, B).border = bdr(top=top_s, bottom=bot_s)
        ws.cell(r0+rel, C).border = bdr(top=top_s, bottom=bot_s)
        ws.cell(r0+rel, D).border = bdr(top=top_s, bottom=bot_s)
        ws.cell(r0+rel, E, ":").font = font(14)
        ws.cell(r0+rel, E).alignment = align("left", wrap=True)
        ws.cell(r0+rel, E).border = bdr(top=top_s, bottom=bot_s)
        val = ws.cell(r0+rel, F, cv(vl_col))
        val.font = font(18)
        val.alignment = align("left", wrap=True)
        val.border = bdr(right="medium", top=top_s, bottom=bot_s)
        val.number_format = METER_FMT if vl_col in (2, 3) else KWH_FMT

    # ── Rows 9-11: ĐƠN GIÁ / THÀNH TIỀN / dòng phụ ──────────────────────
    for rel, label, vl_col in [(9, "ĐƠN GIÁ", 5), (10, "THÀNH TIỀN", 6), (11, "", 7)]:
        ws.merge_cells(start_row=r0+rel, start_column=A, end_row=r0+rel, end_column=D)
        c = ws.cell(r0+rel, A, label)
        c.font = font(16, bold=True)
        c.alignment = align("left")
        c.border = bdr(left="medium", top="thin", bottom="thin")
        for col in [B, C, D]:
            ws.cell(r0+rel, col).border = bdr(top="thin", bottom="thin")
        ws.cell(r0+rel, E, ":").font = font(16)
        ws.cell(r0+rel, E).alignment = align("left", wrap=True)
        ws.cell(r0+rel, E).border = bdr(top="thin", bottom="thin")
        if vl_col == 5:
            if values is not None:
                v = values[5]   # f"{don_gia} đ/kwh"
            else:
                v = f"=VLOOKUP({lookup_ref},'{gt0_name}'!$C$5:$K${last_row},5,0)&\" đ/kwh\""
        else:
            v = cv(vl_col)
        val = ws.cell(r0+rel, F, v)
        val.font = font(18, bold=True)
        val.alignment = align("left", wrap=True)
        val.border = bdr(right="medium", top="thin", bottom="thin")
        if vl_col != 5:
            val.number_format = MONEY_FMT

    # ── Rows 12-13: PHỤ THU KHÁC ─────────────────────────────────────────
    ws.merge_cells(start_row=r0+12, start_column=A, end_row=r0+13, end_column=A)
    ws.cell(r0+12, A, "PHỤ THU KHÁC").font = font(14, bold=True)
    ws.cell(r0+12, A).alignment = align("left", wrap=True)
    ws.cell(r0+12, A).border = bdr(left="medium", right="thin", top="thin", bottom="thin")
    ws.cell(r0+13, A).border = bdr(left="medium", right="thin", bottom="thin")

    for rel, label, vl_col, top_s, bot_s in [
            (12, "Tiền công quản lý", 8, "thin",   "dotted"),
            (13, "",                  None, "dotted", None)]:
        ws.merge_cells(start_row=r0+rel, start_column=B, end_row=r0+rel, end_column=D)
        if label:
            ws.cell(r0+rel, B, label).font = font(14)
            ws.cell(r0+rel, B).alignment = align("left")
        ws.cell(r0+rel, B).border = bdr(top=top_s, bottom=bot_s)
        ws.cell(r0+rel, C).border = bdr(top=top_s, bottom=bot_s)
        ws.cell(r0+rel, D).border = bdr(top=top_s, bottom=bot_s)
        ws.cell(r0+rel, E, ":").font = font(14)
        ws.cell(r0+rel, E).alignment = align("left", wrap=True)
        ws.cell(r0+rel, E).border = bdr(top=top_s)
        val = ws.cell(r0+rel, F, cv(vl_col) if vl_col else None)
        val.font = font(18)
        val.alignment = align("left", wrap=True)
        val.border = bdr(right="medium", top=top_s, bottom=bot_s)
        if vl_col:
            val.number_format = MONEY_FMT

    # ── Row 14: TỔNG SỐ TIỀN PHẢI TRẢ ───────────────────────────────────
    ws.merge_cells(start_row=r0+14, start_column=A, end_row=r0+14, end_column=D)
    c = ws.cell(r0+14, A, "TỔNG SỐ TIỀN PHẢI TRẢ")
    c.font = font(18, bold=True)
    c.alignment = align("left", wrap=True)
    c.border = bdr(left="medium", top="medium", bottom="medium")
    for col in [B, C, D]:
        ws.cell(r0+14, col).border = bdr(top="medium", bottom="medium")
    ws.cell(r0+14, E, ":").font = font(18, bold=True)
    ws.cell(r0+14, E).alignment = align("center", wrap=True)
    ws.cell(r0+14, E).border = bdr(top="medium", bottom="medium")
    val = ws.cell(r0+14, F, cv(9))
    val.font = font(30, bold=True)
    val.alignment = align("left", wrap=True)
    val.border = bdr(right="medium", top="medium", bottom="medium")
    val.number_format = MONEY_FMT

    # ── Rows 15-17: Bằng chữ ─────────────────────────────────────────────
    ws.merge_cells(start_row=r0+15, start_column=A, end_row=r0+17, end_column=A)
    c = ws.cell(r0+15, A, "Bằng chữ: ")
    c.font = font(15, bold=True)
    c.alignment = align("center")
    c.border = bdr(left="medium", top="medium", bottom="thin")
    ws.cell(r0+16, A).border = bdr(left="medium")
    ws.cell(r0+17, A).border = bdr(left="medium", bottom="thin")

    ws.merge_cells(start_row=r0+15, start_column=B, end_row=r0+17, end_column=F)
    # Bằng chữ: dùng text tiếng Việt thay vì formula để tránh lỗi locale
    bang_chu_text = f"{so_sang_chu(total_value)} đồng" if total_value else ""
    val = ws.cell(r0+15, B, bang_chu_text)
    val.font = font(20, bold=True)
    val.alignment = align("left", wrap=True)
    val.border = bdr(right="medium", top="medium", bottom="thin")
    # Bottom border phải đặt trên hàng cuối của vùng merge (row 17)
    ws.cell(r0+17, B).border = bdr(bottom="thin")
    ws.cell(r0+17, C).border = bdr(bottom="thin")
    ws.cell(r0+17, D).border = bdr(bottom="thin")
    ws.cell(r0+17, E).border = bdr(bottom="thin")
    ws.cell(r0+17, F).border = bdr(right="medium", bottom="thin")

    # ── Rows 18-20: Ghi chú ──────────────────────────────────────────────
    # Row 18: blank separator
    ws.merge_cells(start_row=r0+19, start_column=A, end_row=r0+20, end_column=F)
    ghi_chu = ("Ghi chú: Hộ dùng điện đến nộp tiền tại BQL Chợ vào ngày 5 hàng tháng. "
               "Chậm nhất là ngày 12 tháng đó. Nếu quá hạn, BQL sẽ ngừng cung cấp điện.")
    c = ws.cell(r0+19, A, ghi_chu)
    c.font = font(14)
    c.alignment = align("left", "top", wrap=True)
    c.border = bdr(left="medium", right="medium")
    ws.cell(r0+20, A).border = bdr(left="medium", right="medium")

    # ── Rows 21-26: Ngày tháng / chữ ký ─────────────────────────────────
    ws.merge_cells(start_row=r0+21, start_column=D, end_row=r0+21, end_column=F)
    ws.cell(r0+21, D, "Quảng Trị, ngày ... tháng ... năm ...").font = font(14)
    ws.cell(r0+21, D).alignment = align("center", "top", wrap=True)

    ws.merge_cells(start_row=r0+22, start_column=D, end_row=r0+22, end_column=F)
    ws.cell(r0+22, D, "Tổ trưởng").font = font(15, bold=True)
    ws.cell(r0+22, D).alignment = align("center", "top", wrap=True)

    ws.merge_cells(start_row=r0+23, start_column=D, end_row=r0+24, end_column=F)
    ws.merge_cells(start_row=r0+25, start_column=D, end_row=r0+25, end_column=F)
    ws.cell(r0+25, D, "Văn Ngọc Tiến").font = font(15)
    ws.cell(r0+25, D).alignment = align("center", "top", wrap=True)

    # Row 26: đáy khung — bottom phải đặt trên tất cả cell trong merge, right phải đặt trên cell ngoài cùng bên phải
    ws.merge_cells(start_row=r0+26, start_column=A, end_row=r0+26, end_column=B)
    ws.cell(r0+26, A).border = bdr(left="medium", bottom="medium")
    ws.cell(r0+26, B).border = bdr(bottom="medium")
    ws.cell(r0+26, C).border = bdr(bottom="medium")
    ws.merge_cells(start_row=r0+26, start_column=D, end_row=r0+26, end_column=F)
    ws.cell(r0+26, D).border = bdr(bottom="medium")
    ws.cell(r0+26, E).border = bdr(bottom="medium")
    ws.cell(r0+26, F).border = bdr(right="medium", bottom="medium")

    # ── Pass cuối: đảm bảo đường viền trái/phải từ hàng 3 (THÔNG TIN HỘ KD) trở xuống
    # Bỏ qua rows 0-2 (tiêu đề, đơn vị tính, khoảng trống) để không thừa border
    for rel in range(3, BLOCK_SIZE):
        ensure_outer(r0 + rel)


def build_phieu_sheets(wb, gt0_sheet_name, filtered, month, year, last_row):
    title_text = f"GIẤY BÁO TIỀN ĐIỆN THÁNG  {month:02d}/{year}"
    n_records = len(filtered)
    n_sheets  = max(1, ceil(n_records / PHIEU_PER_SHEET))

    col_widths = {
        1: 14.7, 2: 9.3, 3: 13.0, 4: 13.0, 5: 4.7, 6: 46.7,
        7: 4.0,  8: 13.0,  # khoảng cách giữa 2 phiếu
        9: 14.7, 10: 9.3, 11: 13.0, 12: 13.0, 13: 4.7, 14: 46.7,
    }

    for sheet_idx in range(n_sheets):
        sheet_name = ("PHIẾU TIỀN ĐIỆN" if sheet_idx == 0
                      else f"PHIẾU TIỀN ĐIỆN ({sheet_idx + 1})")
        ws = wb.create_sheet(sheet_name)

        for col, w in col_widths.items():
            ws.column_dimensions[get_column_letter(col)].width = w
        ws.page_setup.orientation = "portrait"
        ws.page_setup.paperSize   = 9   # A4

        start_idx    = sheet_idx * PHIEU_PER_SHEET
        sheet_recs   = filtered[start_idx: start_idx + PHIEU_PER_SHEET]

        for r in range(1, 6):
            ws.row_dimensions[r].height = 15.0

        for pair_idx in range(ceil(len(sheet_recs) / 2)):
            li = pair_idx * 2
            ri = li + 1
            base = 6 + pair_idx * STEP

            # chỉ số hàng trong sheet _>0 (bắt đầu row 5)
            l_gt0 = start_idx + li + 5
            r_gt0 = start_idx + ri + 5

            # tổng tiền thực (để tạo Bằng chữ)
            l_rec = sheet_recs[li]
            l_total = ((l_rec[2] - l_rec[1]) * l_rec[3] + (l_rec[4] or 0)
                       if l_rec[1] is not None and l_rec[2] is not None else 0)

            _phieu_block(ws, base,
                         name_ref    = f"='{gt0_sheet_name}'!$C{l_gt0}",
                         lookup_ref  = f"F{base + 3}",
                         gt0_name    = gt0_sheet_name,
                         last_row    = last_row,
                         title_text  = title_text,
                         total_value = l_total,
                         is_right    = False)

            if ri < len(sheet_recs):
                r_rec   = sheet_recs[ri]
                r_total = ((r_rec[2] - r_rec[1]) * r_rec[3] + (r_rec[4] or 0)
                           if r_rec[1] is not None and r_rec[2] is not None else 0)
                _phieu_block(ws, base,
                             name_ref    = f"='{gt0_sheet_name}'!$C{r_gt0}",
                             lookup_ref  = f"N{base + 3}",
                             gt0_name    = gt0_sheet_name,
                             last_row    = last_row,
                             title_text  = title_text,
                             total_value = r_total,
                             is_right    = True)

            for gr in range(BLOCK_SIZE, STEP):
                ws.row_dimensions[base + gr].height = 18.0

        print(f"  Tạo sheet: {sheet_name} ({len(sheet_recs)} phiếu)")


# ─── Sheet PHIẾU IN (giá trị thực, có page break để in) ────────────────────

def build_phieu_sheets_print(wb, filtered, month, year):
    title_text = f"GIẤY BÁO TIỀN ĐIỆN THÁNG  {month:02d}/{year}"
    n_records  = len(filtered)
    n_sheets   = max(1, ceil(n_records / PHIEU_PER_SHEET))

    col_widths = {
        1: 14.7, 2: 9.3, 3: 13.0, 4: 13.0, 5: 4.7, 6: 46.7,
        7: 4.0,
        9: 14.7, 10: 9.3, 11: 13.0, 12: 13.0, 13: 4.7, 14: 46.7,
    }

    for sheet_idx in range(n_sheets):
        sheet_name = ("PHIẾU TIỀN ĐIỆN" if sheet_idx == 0
                      else f"PHIẾU TIỀN ĐIỆN ({sheet_idx + 1})")
        ws = wb.create_sheet(sheet_name)

        for col, w in col_widths.items():
            ws.column_dimensions[get_column_letter(col)].width = w

        # In ấn: A4 portrait, thu nhỏ 53%, margin sát lề để tối đa diện tích in
        ws.page_setup.orientation = 'portrait'
        ws.page_setup.paperSize   = 9      # A4
        ws.page_setup.scale       = 53
        ws.page_margins.left   = 0.0394
        ws.page_margins.right  = 0.0
        ws.page_margins.top    = 0.5906
        ws.page_margins.bottom = 0.5906
        ws.page_margins.header = 0.1969
        ws.page_margins.footer = 0.1969

        start_idx  = sheet_idx * PHIEU_PER_SHEET
        sheet_recs = filtered[start_idx: start_idx + PHIEU_PER_SHEET]
        n_pairs    = ceil(len(sheet_recs) / 2)

        for r in range(1, 6):
            ws.row_dimensions[r].height = 15.0

        for pair_idx in range(n_pairs):
            li   = pair_idx * 2
            ri   = li + 1
            base = 6 + pair_idx * STEP

            def make_values(rec):
                ten, chu_cu, chu_moi, don_gia, phi = rec
                chu_cu   = chu_cu  or 0
                chu_moi  = chu_moi or 0
                phi      = phi     or 0
                tieu_thu = chu_moi - chu_cu
                thanh_tien = tieu_thu * don_gia
                tong       = thanh_tien + phi
                return {
                    'ten': ten,
                    2: chu_cu,
                    3: chu_moi,
                    4: tieu_thu,
                    5: f"{don_gia} đ/kwh",
                    6: thanh_tien,
                    7: 0,
                    8: phi,
                    9: tong,
                }, tong

            l_vals, l_tong = make_values(sheet_recs[li])
            _phieu_block(ws, base,
                         name_ref    = sheet_recs[li][0],
                         lookup_ref  = None,
                         gt0_name    = None,
                         last_row    = None,
                         title_text  = title_text,
                         total_value = l_tong,
                         is_right    = False,
                         values      = l_vals)

            if ri < len(sheet_recs):
                r_vals, r_tong = make_values(sheet_recs[ri])
                _phieu_block(ws, base,
                             name_ref    = sheet_recs[ri][0],
                             lookup_ref  = None,
                             gt0_name    = None,
                             last_row    = None,
                             title_text  = title_text,
                             total_value = r_tong,
                             is_right    = True,
                             values      = r_vals)

            for gr in range(BLOCK_SIZE, STEP):
                ws.row_dimensions[base + gr].height = 18.0

        # Page break sau mỗi 2 cặp phiếu (2 × 32 = 64 hàng, 5 hàng header)
        # break_row = 5 + group_number * 64
        n_groups = ceil(n_pairs / 2)
        for g in range(1, n_groups):          # n_groups-1 breaks giữa các trang
            ws.row_breaks.append(Break(id=5 + g * 64))

        print(f"  Tạo sheet in: {sheet_name} ({len(sheet_recs)} phiếu)")


# ─── Main ───────────────────────────────────────────────────────────────────

def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    input_path = sys.argv[1]
    if not os.path.exists(input_path):
        print(f"Lỗi: Không tìm thấy file '{input_path}'")
        sys.exit(1)

    if len(sys.argv) >= 3:
        output_dir = sys.argv[2]
    else:
        output_dir = os.path.join(os.path.dirname(os.path.dirname(input_path)), "output")
    os.makedirs(output_dir, exist_ok=True)

    print(f"Đọc file: {input_path}")
    month, year, records = read_input(input_path)
    print(f"  → Tháng {month:02d}/{year}, {len(records)} bản ghi")

    all_sheet_name = f"thang{month}.{year}_all"
    gt0_sheet_name = f"thang{month}.{year}_>0"

    # ── File 1: CÔNG THỨC (VLOOKUP formulas) ────────────────────────────────
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    print("Tạo sheet _all ...")
    build_all_sheet(wb, all_sheet_name, month, year, records)

    print("Tạo sheet _>0 ...")
    _, filtered, last_row = build_gt0_sheet(wb, gt0_sheet_name, month, year, records)
    print(f"  → {len(filtered)} bản ghi có tiêu thụ điện > 0")

    print("Tạo các sheet PHIẾU TIỀN ĐIỆN (công thức) ...")
    build_phieu_sheets(wb, gt0_sheet_name, filtered, month, year, last_row)

    out_name = f"TIỀN ĐIỆN THÁNG {month:02d}.{year}_CÔNG THỨC.xlsx"
    out_path  = os.path.join(output_dir, out_name)
    wb.save(out_path)
    print(f"\nĐã lưu: {out_path}")

    # ── File 2: PHIẾU IN (giá trị thực, page break) ─────────────────────────
    wb2 = openpyxl.Workbook()
    wb2.remove(wb2.active)

    print("\nTạo file PHIẾU IN ...")
    print("Tạo sheet _all ...")
    build_all_sheet(wb2, all_sheet_name, month, year, records)

    print("Tạo sheet _>0 ...")
    _, filtered2, _ = build_gt0_sheet(wb2, gt0_sheet_name, month, year, records)

    print("Tạo các sheet PHIẾU TIỀN ĐIỆN (in) ...")
    build_phieu_sheets_print(wb2, filtered2, month, year)

    out_name2 = f"TIỀN ĐIỆN THÁNG {month:02d}.{year}_PHIẾU IN.xlsx"
    out_path2  = os.path.join(output_dir, out_name2)
    wb2.save(out_path2)
    print(f"\nĐã lưu: {out_path2}")


if __name__ == "__main__":
    main()
