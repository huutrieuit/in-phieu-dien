import io
import sys
import openpyxl
import streamlit as st

from tien_dien_tool import (
    parse_month_year,
    build_all_sheet,
    build_gt0_sheet,
    build_phieu_sheets,
    build_phieu_sheets_print,
)


def read_input_stream(file_obj, filename):
    wb = openpyxl.load_workbook(file_obj, data_only=True)
    ws = wb.active

    title = str(ws.cell(1, 1).value or "")
    month, year = parse_month_year(filename, title)

    data_start = 4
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


def process_file(file_obj, filename):
    month, year, records = read_input_stream(file_obj, filename)

    all_sheet_name = f"thang{month}.{year}_all"
    gt0_sheet_name = f"thang{month}.{year}_>0"

    # Tắt print từ các hàm build (chỉ hiện trong server log)
    _old_stdout = sys.stdout
    sys.stdout = io.StringIO()

    try:
        # File 1: CÔNG THỨC
        wb1 = openpyxl.Workbook()
        wb1.remove(wb1.active)
        build_all_sheet(wb1, all_sheet_name, month, year, records)
        _, filtered, last_row = build_gt0_sheet(wb1, gt0_sheet_name, month, year, records)
        build_phieu_sheets(wb1, gt0_sheet_name, filtered, month, year, last_row)
        buf1 = io.BytesIO()
        wb1.save(buf1)
        buf1.seek(0)

        # File 2: PHIẾU IN
        wb2 = openpyxl.Workbook()
        wb2.remove(wb2.active)
        build_all_sheet(wb2, all_sheet_name, month, year, records)
        _, filtered2, _ = build_gt0_sheet(wb2, gt0_sheet_name, month, year, records)
        build_phieu_sheets_print(wb2, filtered2, month, year)
        buf2 = io.BytesIO()
        wb2.save(buf2)
        buf2.seek(0)
    finally:
        sys.stdout = _old_stdout

    name1 = f"TIỀN ĐIỆN THÁNG {month:02d}.{year}_CÔNG THỨC.xlsx"
    name2 = f"TIỀN ĐIỆN THÁNG {month:02d}.{year}_PHIẾU IN.xlsx"

    return month, year, len(records), len(filtered), buf1, buf2, name1, name2


# ─── Streamlit UI ─────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="Phiếu Tiền Điện",
    page_icon="⚡",
    layout="centered",
)

st.title("⚡ Tạo Phiếu Tiền Điện")
st.write("Upload file Excel đầu vào → Tự động tạo và tải về 2 file output.")

with st.expander("Định dạng file input"):
    st.markdown("""
| Cột | Nội dung |
|-----|----------|
| A | STT |
| B | Tên hộ |
| C | Chỉ số cũ |
| D | Chỉ số mới |
| F | Đơn giá (đ/kWh) |
| H | Phí quản lý |

- Hàng 1: Tiêu đề chứa **tháng/năm** (ví dụ: `Tiền điện tháng 3 2026`)
- Dữ liệu bắt đầu từ hàng có STT = 1
""")

uploaded = st.file_uploader(
    "Chọn file Excel đầu vào (.xlsx)",
    type=["xlsx", "xls"],
)

if uploaded:
    with st.spinner("Đang xử lý..."):
        try:
            month, year, n_all, n_gt0, buf1, buf2, name1, name2 = process_file(
                uploaded, uploaded.name
            )

            st.success(
                f"Xử lý thành công!  "
                f"Tháng **{month:02d}/{year}** — "
                f"{n_all} bản ghi, **{n_gt0}** hộ có tiêu thụ > 0"
            )

            col1, col2 = st.columns(2)
            with col1:
                st.download_button(
                    label="📥 Tải File CÔNG THỨC",
                    data=buf1,
                    file_name=name1,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            with col2:
                st.download_button(
                    label="🖨️ Tải File PHIẾU IN",
                    data=buf2,
                    file_name=name2,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

        except ValueError as e:
            st.error(f"Lỗi đọc dữ liệu: {e}")
        except Exception as e:
            st.error(f"Lỗi xử lý: {e}")
