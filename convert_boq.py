import math
import openpyxl
from openpyxl.styles import Alignment

INPUT_BOQ = r"E:\AI\transferboq\Form BOQ chi tiết . SEN mong muốn.xlsx"
TEMPLATE_FILE = r"E:\AI\transferboq\Maufastcons.xlsx"
OUTPUT_FILE = r"E:\AI\transferboq\Fastcons_BOQ_Ready.xlsx"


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


def format_vi_decimal(val: float, decimals: int = 4) -> str:
    """Định dạng số thập phân theo chuẩn FastCons (dấu ',' thập phân, dấu '.' hàng nghìn)."""
    rounded = round(val, decimals)
    if rounded == int(rounded):
        return f"{int(rounded):,}".replace(",", ".")
    s = f"{rounded:,.{decimals}f}".rstrip("0").rstrip(".")
    return s.replace(",", "_").replace(".", ",").replace("_", ".")


def format_vi_integer(val: float) -> str:
    """Định dạng số nguyên tiền tệ theo chuẩn FastCons (dấu '.' hàng nghìn, vd: 208.500)."""
    return f"{int(round(val)):,}".replace(",", ".")


def format_resource_line(code: str, qty: float, price: float, amount: float) -> str:
    """Format chuẩn 1 dòng dự trù FastCons: Mã;Định mức;Đơn giá;Thành tiền;;;1"""
    qty_str = format_vi_decimal(qty, decimals=2)
    price_str = format_vi_integer(price)
    amount_str = format_vi_integer(amount)
    return f"{code};{qty_str};{price_str};{amount_str};;;1"


def extract_sen_boq(boq_path: str) -> list[dict]:
    wb = openpyxl.load_workbook(boq_path, read_only=True, data_only=True)
    ws = wb.active

    raw_rows = list(ws.iter_rows(min_row=1, max_col=12, values_only=True))
    wb.close()

    records: list[dict] = []
    current_item: dict | None = None
    current_section: str | None = None  # "MATERIAL" | "LABOR" | None

    for row in raw_rows[2:]:  # Bỏ qua 2 dòng header (row 1, 2)
        col_a = row[0]   # STT / Chỉ mục
        col_b = row[1]   # Mã
        col_c = row[2]   # Thành phần hao phí / Tên hạng mục
        col_d = row[3]   # Đơn vị
        col_e = row[4]   # Khối lượng
        col_f = row[5]   # GIÁ NET - Vật tư
        col_g = row[6]   # GIÁ NET - Nhân công
        col_j = row[9]   # Khối lượng định mức
        col_k = row[10]  # Đơn giá (định mức)
        col_l = row[11]  # Thành tiền (định mức)

        # Bỏ qua dòng trống hoàn toàn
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
                current_section = "MATERIAL"
            elif c_lower == "nhân công":
                current_section = "LABOR"
            else:
                current_section = None
            continue

        # 3. Dòng chi tiết Vật liệu hoặc Nhân công (có Mã ở Cột B)
        if not is_empty(col_b) and current_section in {"MATERIAL", "LABOR"}:
            res_code = str(col_b).strip()
            res_qty = to_float(col_j, default=0.0)
            if res_qty <= 0:
                continue

            res_price = to_float(col_k, default=0.0)
            res_amount = to_float(col_l, default=0.0)

            line = format_resource_line(res_code, res_qty, res_price, res_amount)
            if current_section == "MATERIAL":
                current_item["materials"].append(line)
            else:
                current_item["labors"].append(line)

    if current_item is not None:
        records.append(current_item)

    return records


def write_fastcons_file(template_path: str, output_path: str, records: list[dict]) -> None:
    wb = openpyxl.load_workbook(template_path)
    ws = wb.active

    start_row = 2
    for offset, item in enumerate(records):
        row_idx = start_row + offset
        ws.cell(row=row_idx, column=1, value=item["stt"])                  # A: Chỉ mục
        if item["code"] is not None:
            ws.cell(row=row_idx, column=2, value=item["code"])             # B: Mã số
        ws.cell(row=row_idx, column=3, value=item["name"])                 # C: Tên hạng mục
        if item["unit"] is not None:
            ws.cell(row=row_idx, column=4, value=item["unit"])             # D: Đơn vị
        if item["qty"] is not None:
            ws.cell(row=row_idx, column=5, value=item["qty"])              # E: Khối lượng
        if item["mat_unit_price"] is not None:
            ws.cell(row=row_idx, column=7, value=item["mat_unit_price"])   # G: Đơn giá vật liệu
        if item["labor_unit_price"] is not None:
            ws.cell(row=row_idx, column=8, value=item["labor_unit_price"]) # H: Đơn giá nhân công

        if item["materials"]:
            cell_n = ws.cell(row=row_idx, column=14, value="\n".join(item["materials"]))  # N: Dự trù vật liệu
            cell_n.alignment = Alignment(wrap_text=True, vertical="top")

        if item["labors"]:
            cell_o = ws.cell(row=row_idx, column=15, value="\n".join(item["labors"]))     # O: Dự trù nhân công
            cell_o.alignment = Alignment(wrap_text=True, vertical="top")

    wb.save(output_path)
    wb.close()


def main() -> None:
    records = extract_sen_boq(INPUT_BOQ)
    write_fastcons_file(TEMPLATE_FILE, OUTPUT_FILE, records)
    print(f"Đã xử lý {len(records)} dòng từ '{INPUT_BOQ}' -> '{OUTPUT_FILE}'")
    for item in records:
        print(
            f"  [{item['stt']}] {item['code'] or '-':<8} | ĐV={item['unit'] or '-':<4} | "
            f"KL={item['qty'] or '-':<6} | ĐG_VL={item['mat_unit_price'] or '-':<10} | "
            f"ĐG_NC={item['labor_unit_price'] or '-':<9} | "
            f"VL={len(item['materials'])} | NC={len(item['labors'])}"
        )


if __name__ == "__main__":
    main()
