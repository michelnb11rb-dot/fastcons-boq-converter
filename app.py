import io
import math
import os
import re
import zipfile

import openpyxl
from openpyxl.styles import Alignment
import streamlit as st

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_TEMPLATE_PATH = os.path.join(BASE_DIR, "Maufastcons.xlsx")

CATALOG_HEADERS = [
    "STT",
    "Mã hàng",
    "Tên hàng",
    "Phân loại",
    "Nhóm hàng",
    "Chủng loại",
    "Thương hiệu",
    "Xuất xứ",
    "Vị trí",
    "Thông số kỹ thuật",
    "Giá vốn",
    "Giá bán buôn",
    "Giá bán lẻ",
    "VAT",
    "Trọng lượng",
    "Đơn vị cơ bản",
    "Định mức tồn ít nhất",
    "Định mức tồn nhiều nhất",
    "Mã HH liên quan",
    "Mô tả",
    "Loại hàng",
]


def is_empty(val) -> bool:
    if val is None:
        return True
    if isinstance(val, float) and math.isnan(val):
        return True
    if isinstance(val, str) and val.strip() == "":
        return True
    return False


def to_float(val, default: float = 0.0) -> float:
    if is_empty(val):
        return default
    try:
        return float(val)
    except (ValueError, TypeError):
        return default


def format_vi_decimal(val: float, decimals: int = 2) -> str:
    """Định dạng số thập phân theo chuẩn FastCons (dấu ',' thập phân, dấu '.' hàng nghìn)."""
    rounded = round(val, decimals)
    if rounded == int(rounded):
        return f"{int(rounded):,}".replace(",", ".")
    s = f"{rounded:,.{decimals}f}".rstrip("0").rstrip(".")
    return s.replace(",", "_").replace(".", ",").replace("_", ".")


def format_vi_integer(val: float) -> str:
    """Định dạng số nguyên tiền tệ theo chuẩn FastCons (dấu '.' hàng nghìn)."""
    return f"{int(round(val)):,}".replace(",", ".")


def format_resource_line(code: str, qty: float, price: float, amount: float) -> str:
    """Format chuẩn 1 dòng dự trù FastCons: Mã;Định mức;Đơn giá;Thành tiền;;;1"""
    qty_str = format_vi_decimal(qty, decimals=2)
    price_str = format_vi_integer(price)
    amount_str = format_vi_integer(amount)
    return f"{code};{qty_str};{price_str};{amount_str};;;1"


def sanitize_filename_part(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\s]+', "_", name.strip())
    return cleaned.strip("_") or "KhachHang"


def read_excel_rows(file_bytes: bytes, filename: str) -> tuple[list[tuple], str]:
    """Đọc dữ liệu các dòng (tối đa 12 cột) từ file .xlsx hoặc .xls."""
    ext = os.path.splitext(filename.lower())[1]
    if ext == ".xls":
        import xlrd

        book = xlrd.open_workbook(file_contents=file_bytes)
        sheet = book.sheet_by_index(0)
        rows = []
        for r in range(sheet.nrows):
            row_vals = [sheet.cell_value(r, c) if c < sheet.ncols else None for c in range(12)]
            rows.append(tuple(row_vals))
        return rows, sheet.name

    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    ws = wb.active
    sheet_name = ws.title
    rows = list(ws.iter_rows(min_row=1, max_col=12, values_only=True))
    wb.close()
    return rows, sheet_name


def parse_boq_data(raw_rows: list[tuple]) -> tuple[list[dict], list[dict]]:
    """
    Trích xuất:
    1) Danh sách hạng mục BOQ (records) để ghi vào Maufastcons.xlsx
    2) Danh mục hàng hóa duy nhất (catalog_items) gồm Vật liệu & Nhân công
    """
    records: list[dict] = []
    catalog_map: dict[str, dict] = {}
    current_item: dict | None = None
    current_section: str | None = None  # "Vật liệu" | "Nhân công" | None

    for row in raw_rows[2:]:  # Bỏ qua 2 dòng header (row 1, 2)
        padded = list(row) + [None] * max(0, 12 - len(row))
        col_a, col_b, col_c, col_d, col_e, col_f, col_g, _, _, col_j, col_k, col_l = padded[:12]

        if all(is_empty(v) for v in (col_a, col_b, col_c, col_j, col_k)):
            continue

        # 1. Dòng có STT ở Cột A -> Nhóm hạng mục hoặc Hạng mục chính
        if not is_empty(col_a):
            if current_item is not None:
                records.append(current_item)

            stt_str = str(col_a).strip()
            code_str = str(col_b).strip() if not is_empty(col_b) else None
            name_str = str(col_c).strip() if not is_empty(col_c) else ""
            unit_str = str(col_d).strip() if not is_empty(col_d) else None
            qty_val = to_float(col_e, default=0.0) if not is_empty(col_e) else None
            mat_unit_price = int(round(to_float(col_f, 0.0))) if not is_empty(col_f) else None
            labor_unit_price = int(round(to_float(col_g, 0.0))) if not is_empty(col_g) else None

            current_item = {
                "stt": stt_str,
                "code": code_str,
                "name": name_str,
                "unit": unit_str,
                "qty": qty_val,
                "mat_unit_price": mat_unit_price,
                "labor_unit_price": labor_unit_price,
                "materials": [],
                "labors": [],
            }
            current_section = None
            continue

        if current_item is None:
            continue

        # 2. Dòng tiêu đề nhóm con ("Vật liệu" / "Nhân công")
        if is_empty(col_b) and not is_empty(col_c):
            c_lower = str(col_c).strip().lower()
            if c_lower == "vật liệu":
                current_section = "Vật liệu"
            elif c_lower == "nhân công":
                current_section = "Nhân công"
            else:
                current_section = None
            continue

        # 3. Dòng chi tiết Vật liệu hoặc Nhân công (có Mã ở Cột B)
        if not is_empty(col_b) and current_section in {"Vật liệu", "Nhân công"}:
            res_code = str(col_b).strip()
            res_qty = to_float(col_j, default=0.0)
            if res_qty <= 0:
                continue

            res_price = to_float(col_k, default=0.0)
            res_amount = to_float(col_l, default=0.0)

            line = format_resource_line(res_code, res_qty, res_price, res_amount)
            if current_section == "Vật liệu":
                current_item["materials"].append(line)
            else:
                current_item["labors"].append(line)

            if res_code not in catalog_map:
                res_name = str(col_c).strip() if not is_empty(col_c) else res_code
                res_unit = str(col_d).strip() if not is_empty(col_d) else "cái"
                catalog_map[res_code] = {
                    "STT": len(catalog_map) + 1,
                    "Mã hàng": res_code,
                    "Tên hàng": res_name,
                    "Phân loại": current_section,
                    "Đơn vị cơ bản": res_unit,
                    "Đơn giá": int(round(res_price)),
                }

    if current_item is not None:
        records.append(current_item)

    return records, list(catalog_map.values())


def build_catalog_excel_bytes(catalog_items: list[dict]) -> bytes:
    """Tạo file Excel DanhMucHangHoa đúng chuẩn 21 cột của FastCons."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Hàng hóa"
    ws.append(CATALOG_HEADERS)

    for item in catalog_items:
        ws.append([
            item["STT"],
            item["Mã hàng"],
            item["Tên hàng"],
            item["Phân loại"],
            "",
            "",
            "",
            "",
            "",
            "",
            item["Đơn giá"],
            0,
            0,
            "",
            "",
            item["Đơn vị cơ bản"],
            "",
            "",
            "",
            "",
            "",
        ])

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def build_boq_excel_bytes(template_bytes: bytes, records: list[dict]) -> bytes:
    """Ghi dữ liệu BOQ vào file mẫu Maufastcons.xlsx và trả về bytes."""
    wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
    ws = wb.active

    start_row = 2
    for offset, item in enumerate(records):
        row_idx = start_row + offset
        ws.cell(row=row_idx, column=1, value=item["stt"])
        if item["code"] is not None:
            ws.cell(row=row_idx, column=2, value=item["code"])
        ws.cell(row=row_idx, column=3, value=item["name"])
        if item["unit"] is not None:
            ws.cell(row=row_idx, column=4, value=item["unit"])
        if item["qty"] is not None:
            ws.cell(row=row_idx, column=5, value=item["qty"])
        if item["mat_unit_price"] is not None:
            ws.cell(row=row_idx, column=7, value=item["mat_unit_price"])
        if item["labor_unit_price"] is not None:
            ws.cell(row=row_idx, column=8, value=item["labor_unit_price"])

        if item["materials"]:
            cell_n = ws.cell(row=row_idx, column=14, value="\n".join(item["materials"]))
            cell_n.alignment = Alignment(wrap_text=True, vertical="top")

        if item["labors"]:
            cell_o = ws.cell(row=row_idx, column=15, value="\n".join(item["labors"]))
            cell_o.alignment = Alignment(wrap_text=True, vertical="top")

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def build_zip_bytes(file1_name: str, file1_bytes: bytes, file2_name: str, file2_bytes: bytes) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(file1_name, file1_bytes)
        zf.writestr(file2_name, file2_bytes)
    return buf.getvalue()


def main() -> None:
    st.set_page_config(
        page_title="Công cụ Chuyển đổi BOQ sang chuẩn FastCons",
        page_icon="📘",
        layout="wide",
    )

    st.markdown(
        """
        <style>
        .stApp {
            background-color: #F8FAFC;
        }
        .header-box {
            background: linear-gradient(135deg, #1E3A8A 0%, #2563EB 100%);
            padding: 1.5rem 2rem;
            border-radius: 12px;
            color: #FFFFFF;
            margin-bottom: 1.5rem;
            box-shadow: 0 4px 12px rgba(37, 99, 235, 0.15);
        }
        .header-box h1 {
            margin: 0;
            font-size: 1.8rem;
            font-weight: 700;
            color: #FFFFFF;
        }
        .header-box p {
            margin: 0.4rem 0 0 0;
            font-size: 0.98rem;
            color: #DBEAFE;
        }
        .metric-card {
            background-color: #FFFFFF;
            border: 1px solid #DBEAFE;
            border-left: 4px solid #2563EB;
            border-radius: 8px;
            padding: 0.9rem 1.1rem;
            box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04);
        }
        .metric-label {
            font-size: 0.85rem;
            color: #64748B;
            margin-bottom: 0.25rem;
        }
        .metric-value {
            font-size: 1.45rem;
            font-weight: 700;
            color: #1E3A8A;
        }
        div.stDownloadButton > button {
            background-color: #2563EB;
            color: #FFFFFF;
            border: none;
            border-radius: 8px;
            font-weight: 600;
            padding: 0.6rem 1rem;
        }
        div.stDownloadButton > button:hover {
            background-color: #1D4ED8;
            color: #FFFFFF;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="header-box">
            <h1>Công cụ Chuyển đổi BOQ sang chuẩn FastCons</h1>
            <p>Trích xuất tự động Danh mục Hàng hóa (21 cột) và file BOQ Dự trù Vật liệu &amp; Nhân công đúng định dạng import FastCons.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    col_left, col_right = st.columns([2, 1])
    with col_left:
        uploaded_boq = st.file_uploader(
            "1. Tải lên file BOQ nguồn của khách hàng (.xlsx, .xls)",
            type=["xlsx", "xls"],
        )
    with col_right:
        project_name = st.text_input(
            "2. Tên dự án / Khách hàng (hậu tố tên file)",
            value="SEN",
            placeholder="VD: SEN, Vinhomes...",
        )

    if not os.path.exists(DEFAULT_TEMPLATE_PATH):
        st.error(f"Không tìm thấy file mẫu FastCons tại: `{DEFAULT_TEMPLATE_PATH}`")
        return

    if uploaded_boq is None:
        st.info("Vui lòng tải lên file Excel BOQ nguồn để hệ thống phân tích và hiển thị dữ liệu xem trước.")
        return

    try:
        raw_rows, sheet_name = read_excel_rows(uploaded_boq.getvalue(), uploaded_boq.name)
        records, catalog_items = parse_boq_data(raw_rows)
    except Exception as exc:
        st.error(f"Lỗi khi đọc hoặc phân tích file BOQ: {exc}")
        return

    if not records:
        st.warning("Không tìm thấy dữ liệu hạng mục hợp lệ trong sheet đầu tiên của file đã tải lên.")
        return

    with open(DEFAULT_TEMPLATE_PATH, "rb") as f:
        template_bytes = f.read()

    safe_suffix = sanitize_filename_part(project_name)
    catalog_filename = f"DanhMucHangHoa_{safe_suffix}_FastCons.xlsx"
    boq_filename = "Fastcons_BOQ_Ready.xlsx"
    zip_filename = f"FastCons_BOQ_{safe_suffix}.zip"

    catalog_bytes = build_catalog_excel_bytes(catalog_items)
    boq_bytes = build_boq_excel_bytes(template_bytes, records)
    zip_bytes = build_zip_bytes(catalog_filename, catalog_bytes, boq_filename, boq_bytes)

    total_items = sum(1 for r in records if r["code"])
    total_mat = sum(1 for c in catalog_items if c["Phân loại"] == "Vật liệu")
    total_labor = sum(1 for c in catalog_items if c["Phân loại"] == "Nhân công")

    m1, m2, m3, m4 = st.columns(4)
    with m1:
        st.markdown(f'<div class="metric-card"><div class="metric-label">Tổng dòng BOQ (kể cả nhóm)</div><div class="metric-value">{len(records)}</div></div>', unsafe_allow_html=True)
    with m2:
        st.markdown(f'<div class="metric-card"><div class="metric-label">Hạng mục công việc</div><div class="metric-value">{total_items}</div></div>', unsafe_allow_html=True)
    with m3:
        st.markdown(f'<div class="metric-card"><div class="metric-label">Mã Vật liệu duy nhất</div><div class="metric-value">{total_mat}</div></div>', unsafe_allow_html=True)
    with m4:
        st.markdown(f'<div class="metric-card"><div class="metric-label">Mã Nhân công duy nhất</div><div class="metric-value">{total_labor}</div></div>', unsafe_allow_html=True)

    st.caption(f"Đã đọc sheet `{sheet_name}` từ file `{uploaded_boq.name}`.")

    tab_catalog, tab_boq = st.tabs([
        f"Xem trước Danh mục Hàng hóa ({len(catalog_items)} mã)",
        f"Xem trước BOQ FastCons ({len(records)} dòng)",
    ])

    with tab_catalog:
        if catalog_items:
            preview_catalog = [
                {
                    "STT": item["STT"],
                    "Mã hàng": item["Mã hàng"],
                    "Tên hàng": item["Tên hàng"],
                    "Phân loại": item["Phân loại"],
                    "Đơn vị cơ bản": item["Đơn vị cơ bản"],
                    "Đơn giá": f"{item['Đơn giá']:,}",
                }
                for item in catalog_items
            ]
            st.dataframe(preview_catalog, use_container_width=True, hide_index=True)
        else:
            st.info("Không trích xuất được mã vật liệu hay nhân công nào.")

    with tab_boq:
        preview_boq = [
            {
                "Chỉ mục": r["stt"],
                "Mã số": r["code"] or "",
                "Tên hạng mục": r["name"],
                "Đơn vị": r["unit"] or "",
                "Khối lượng": r["qty"] if r["qty"] is not None else "",
                "Đơn giá VL": f"{r['mat_unit_price']:,}" if r["mat_unit_price"] is not None else "",
                "Đơn giá NC": f"{r['labor_unit_price']:,}" if r["labor_unit_price"] is not None else "",
                "Dự trù vật liệu": "\n".join(r["materials"]),
                "Dự trù nhân công": "\n".join(r["labors"]),
            }
            for r in records
        ]
        st.dataframe(preview_boq, use_container_width=True, hide_index=True)

    st.subheader("Tải xuống kết quả chuẩn FastCons")
    d1, d2, d3 = st.columns(3)
    with d1:
        st.download_button(
            label=f"Tải File 1: {catalog_filename}",
            data=catalog_bytes,
            file_name=catalog_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with d2:
        st.download_button(
            label=f"Tải File 2: {boq_filename}",
            data=boq_bytes,
            file_name=boq_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with d3:
        st.download_button(
            label=f"Tải trọn bộ (.zip): {zip_filename}",
            data=zip_bytes,
            file_name=zip_filename,
            mime="application/zip",
            use_container_width=True,
        )


if __name__ == "__main__":
    main()
