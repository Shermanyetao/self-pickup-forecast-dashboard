import re
import posixpath
import shutil
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from openpyxl import load_workbook, Workbook

# =========================
# Configuration
# =========================
BASE_DIR = Path(__file__).resolve().parent
EXCEL_PATH = str(BASE_DIR / "demo_self_pickup_merchant_share.xlsx")
OUTPUT_PATH = str(BASE_DIR / "cleaned_pickup_merchant_share.xlsx")
MERCHANT_ONLY_OUTPUT_PATH = str(BASE_DIR / "merchant_share_cleaned.xlsx")
APPEND_MODE = True  # True=append to an existing cleaned workbook；False=create a new cleaned workbook

WAREHOUSE_MAPPING = {
    "GPT": "ATL",
    "ROA": "JFK",
}


def resolve_source_file(excel_path):
    source_file = Path(excel_path)
    if source_file.exists():
        return source_file

    report_date = extract_report_date(source_file.name)
    if report_date:
        candidates = sorted(source_file.parent.glob(f"{report_date}_self_pickup_merchant_share*.xlsx"))
        candidates = [p for p in candidates if not p.name.startswith(".~")]
        if candidates:
            return candidates[0]

    return source_file


# =========================
# Utility functions
# =========================
def clean_text(value):
    if value is None:
        return None
    text = str(value).strip()
    return text if text != "" else None


def parse_percent(value):
    """Convert percent-like values such as 61.86%, 0.6186, or 61.86% to 0.6186 when possible."""
    if value is None or value == "":
        return None

    if isinstance(value, (int, float)):
        num = float(value)
        return num / 100 if num > 1 else num

    text = str(value).strip().replace("%", "")
    if text in {"—", "-", "None"}:
        return None

    try:
        num = float(text)
        if "%" in str(value) or num > 1:
            return num / 100
        return num
    except ValueError:
        return None


def parse_int(value):
    if value is None or value == "":
        return None
    try:
        return int(float(value))
    except Exception:
        return None


def extract_report_date(text):
    if not text:
        return None
    m = re.search(r"(\d{4}-\d{2}-\d{2})", str(text))
    return m.group(1) if m else None


def get_or_fill_warehouse(raw_value, last_warehouse):
    value = clean_text(raw_value)
    if value:
        return map_warehouse(value)
    return last_warehouse


def map_warehouse(warehouse):
    warehouse = clean_text(warehouse)
    if not warehouse:
        return warehouse
    return WAREHOUSE_MAPPING.get(warehouse, warehouse)


def should_skip_region_row(warehouse):
    """
    Skip aggregate rows that should not be retained in self_pickup_region_share.
    """
    if not warehouse:
        return False

    warehouse = warehouse.strip()
    exact_skip = {"\u5168\u90e8\u4ed3\u5e93\u5408\u8ba1", "\u5168\u90e8\u4ed3\u5e93", "\u5408\u8ba1", "\u603b\u8ba1"}
    if warehouse in exact_skip:
        return True

    if "\u5168\u90e8\u4ed3\u5e93" in warehouse:
        return True

    return False


def ensure_sheet_headers(ws, headers):
    if ws.max_row == 1 and all(ws.cell(1, c + 1).value is None for c in range(len(headers))):
        for idx, header in enumerate(headers, start=1):
            ws.cell(row=1, column=idx, value=header)
        return

    first_row = [ws.cell(1, c + 1).value for c in range(len(headers))]
    if first_row != headers:
        if ws.max_row == 1 and all(v is None for v in first_row):
            for idx, header in enumerate(headers, start=1):
                ws.cell(row=1, column=idx, value=header)


def percent_to_excel_number_format(ws, col_idx):
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=col_idx).number_format = '0.00%'


def auto_fit_basic(ws):
    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            value = "" if cell.value is None else str(cell.value)
            if len(value) > max_len:
                max_len = len(value)
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 28)


def build_existing_keys(ws, key_cols):
    keys = set()
    if ws.max_row < 2:
        return keys
    for row in range(2, ws.max_row + 1):
        key = tuple(ws.cell(row=row, column=col).value for col in key_cols)
        keys.add(key)
    return keys


def add_numbers(left, right):
    if left is None:
        return right
    if right is None:
        return left
    return left + right


def resolve_zip_target(base_path, target):
    """
    An Excel xlsx file is a zip archive; relationship targets are relative paths.
    Convert xl/worksheets/_rels/sheet1.xml.rels + ../drawings/drawing1.xml
    to xl/drawings/drawing1.xml.
    """
    rel_dir = posixpath.dirname(base_path)
    if rel_dir.endswith("_rels"):
        rel_dir = posixpath.dirname(rel_dir)
    return posixpath.normpath(posixpath.join(rel_dir, target))


def repair_missing_drawing_refs(xlsx_path):
    """
    When openpyxl reads workbooks re-saved by Excel or R, stale drawing
    relationships can point to missing xl/drawings/drawing*.xml files and raise KeyError.
    This function only removes missing drawing/vmlDrawing relationships and matching worksheet tags; it does not modify cell data.
    """
    xlsx_path = Path(xlsx_path)
    if not xlsx_path.exists():
        return False

    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    ws_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    office_rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", rel_ns)
    ET.register_namespace("r", office_rel_ns)

    changed = False
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        source_names = zin.namelist()
        source_set = set(source_names)
        replacements = {}

        for rel_name in source_names:
            if not (rel_name.startswith("xl/worksheets/_rels/") and rel_name.endswith(".rels")):
                continue

            rel_root = ET.fromstring(zin.read(rel_name))
            remove_ids = set()
            for relationship in list(rel_root):
                rel_type = relationship.attrib.get("Type", "")
                if not (rel_type.endswith("/drawing") or rel_type.endswith("/vmlDrawing")):
                    continue

                target = relationship.attrib.get("Target", "")
                target_path = resolve_zip_target(rel_name, target)
                if target_path not in source_set:
                    remove_ids.add(relationship.attrib.get("Id"))
                    rel_root.remove(relationship)

            if not remove_ids:
                continue

            replacements[rel_name] = ET.tostring(rel_root, encoding="utf-8", xml_declaration=True)
            changed = True

            sheet_file = posixpath.basename(rel_name).replace(".rels", "")
            sheet_name = posixpath.normpath(posixpath.join(posixpath.dirname(posixpath.dirname(rel_name)), sheet_file))
            if sheet_name in source_set:
                sheet_root = ET.fromstring(zin.read(sheet_name))
                for tag_name in ["drawing", "legacyDrawing", "legacyDrawingHF"]:
                    for element in list(sheet_root.findall(f"{{{ws_ns}}}{tag_name}")):
                        rel_id = element.attrib.get(f"{{{office_rel_ns}}}id")
                        if rel_id in remove_ids:
                            sheet_root.remove(element)
                replacements[sheet_name] = ET.tostring(sheet_root, encoding="utf-8", xml_declaration=True)

        if not changed:
            return False

        fd, temp_name = tempfile.mkstemp(suffix=".xlsx", dir=str(xlsx_path.parent))
        Path(temp_name).unlink(missing_ok=True)
        try:
            with zipfile.ZipFile(temp_name, "w", zipfile.ZIP_DEFLATED) as zout:
                for name in source_names:
                    if name in replacements:
                        zout.writestr(name, replacements[name])
                    else:
                        zout.writestr(name, zin.read(name))
            backup_path = xlsx_path.with_suffix(xlsx_path.suffix + ".drawing_backup")
            if not backup_path.exists():
                shutil.copy2(xlsx_path, backup_path)
            shutil.move(temp_name, xlsx_path)
        finally:
            Path(temp_name).unlink(missing_ok=True)

    return True


def normalize_existing_warehouse_rows(ws, key_cols, sum_cols):
    """
    Normalize existing warehouse rows and merge duplicate keys left by append mode.
    """
    key_to_row = {}
    rows_to_delete = []

    for row in range(2, ws.max_row + 1):
        warehouse_col = key_cols[1]
        old_warehouse = clean_text(ws.cell(row=row, column=warehouse_col).value)
        new_warehouse = map_warehouse(old_warehouse)
        ws.cell(row=row, column=warehouse_col, value=new_warehouse)

        key = tuple(ws.cell(row=row, column=col).value for col in key_cols)
        if key not in key_to_row:
            key_to_row[key] = row
            continue

        target_row = key_to_row[key]
        for col in sum_cols:
            ws.cell(
                row=target_row,
                column=col,
                value=add_numbers(ws.cell(row=target_row, column=col).value, ws.cell(row=row, column=col).value),
            )
        rows_to_delete.append(row)

    for row in reversed(rows_to_delete):
        ws.delete_rows(row)


# =========================
# Create or read cleaned workbook
# =========================
def open_or_create_output_workbook(output_path):
    output_file = Path(output_path)
    if APPEND_MODE and output_file.exists():
        try:
            wb = load_workbook(output_file)
        except KeyError as exc:
            if "xl/drawings/" not in str(exc):
                raise
            repaired = repair_missing_drawing_refs(output_file)
            if not repaired:
                raise
            wb = load_workbook(output_file)
    else:
        wb = Workbook()
        default_sheet = wb.active
        wb.remove(default_sheet)

    required_sheets = {
        "self_pickup_summary": [
            "report_date", "total_orders", "candidate_199_orders",
            "confirmed_pickup_orders", "pickup_rate", "source_file"
        ],
        "self_pickup_region_share": [
            "report_date", "warehouse", "pickup_count",
            "share_of_total_orders", "share_of_total_pickup",
            "share_of_parent_region_pickup", "source_file"
        ],
        "region_merchant_share": [
            "report_date", "warehouse", "merchant_id",
            "merchant_name", "order_count", "share", "source_file"
        ],
        "atl_merchant_share": [
            "report_date", "warehouse", "merchant_id",
            "merchant_name", "order_count", "share", "source_file"
        ],
        "self_pickup_merchant_share": [
            "report_date", "merchant_id", "merchant_name",
            "atl_local_190_199", "atl_total_190_199",
            "atl_local_share", "source_file"
        ],
    }

    for sheet_name, headers in required_sheets.items():
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb.create_sheet(sheet_name)
        ensure_sheet_headers(ws, headers)

    normalize_existing_warehouse_rows(wb["self_pickup_region_share"], [1, 2, 7], [3, 4, 5, 6])
    normalize_existing_warehouse_rows(wb["region_merchant_share"], [1, 2, 3, 7], [5, 6])
    normalize_existing_warehouse_rows(wb["atl_merchant_share"], [1, 2, 3, 7], [5, 6])

    return wb


# =========================
# Read raw Excel and write cleaned Excel
# =========================
def append_self_pickup_sheet(source_ws, target_ws, region_ws, source_file):
    report_date = extract_report_date(source_ws["A1"].value)
    if not report_date:
        raise ValueError("In the self-pickup sheet, A1 does not contain a recognizable date")

    existing_keys = build_existing_keys(target_ws, [1, 6])
    summary_key = (report_date, source_file)

    total_orders = parse_int(source_ws["A3"].value)
    candidate_199_orders = parse_int(source_ws["B3"].value)
    confirmed_pickup_orders = parse_int(source_ws["C3"].value)
    pickup_rate = parse_percent(source_ws["D3"].value)

    if summary_key not in existing_keys:
        target_ws.append([
            report_date,
            total_orders,
            candidate_199_orders,
            confirmed_pickup_orders,
            pickup_rate,
            source_file,
        ])

    region_rows = {}
    row = 6
    while True:
        warehouse = map_warehouse(source_ws[f"A{row}"].value)
        pickup_count = source_ws[f"B{row}"].value
        share_total = source_ws[f"C{row}"].value
        share_pickup = source_ws[f"D{row}"].value
        share_parent = source_ws[f"E{row}"].value

        if all(v in (None, "") for v in [warehouse, pickup_count, share_total, share_pickup, share_parent]):
            break

        if should_skip_region_row(warehouse):
            row += 1
            continue

        row_key = (report_date, warehouse, source_file)
        current = region_rows.setdefault(row_key, [None, None, None, None])
        current[0] = add_numbers(current[0], parse_int(pickup_count))
        current[1] = add_numbers(current[1], parse_percent(share_total))
        current[2] = add_numbers(current[2], parse_percent(share_pickup))
        current[3] = add_numbers(current[3], parse_percent(share_parent))

        row += 1

    region_existing_keys = build_existing_keys(region_ws, [1, 2, 7])
    for row_key, values in region_rows.items():
        if row_key not in region_existing_keys:
            report_date, warehouse, source_file = row_key
            region_ws.append([
                report_date,
                warehouse,
                values[0],
                values[1],
                values[2],
                values[3],
                source_file,
            ])
            region_existing_keys.add(row_key)


def append_merchant_sheet(source_ws, target_ws, source_file):
    report_date = extract_report_date(source_ws["A1"].value)
    if not report_date:
        raise ValueError(f"In sheet [{source_ws.title}], A1 does not contain a recognizable date")

    merchant_rows = {}
    last_warehouse = None
    row = 3

    while True:
        raw_wh = source_ws[f"A{row}"].value
        merchant_id = clean_text(source_ws[f"B{row}"].value)
        merchant_name = clean_text(source_ws[f"C{row}"].value)
        order_count = source_ws[f"D{row}"].value
        share = source_ws[f"E{row}"].value

        if all(v in (None, "") for v in [raw_wh, merchant_id, merchant_name, order_count, share]):
            break

        warehouse = get_or_fill_warehouse(raw_wh, last_warehouse)
        last_warehouse = warehouse

        row_key = (report_date, warehouse, merchant_id, source_file)
        current = merchant_rows.setdefault(row_key, [merchant_name, None, None])
        current[1] = add_numbers(current[1], parse_int(order_count))
        current[2] = add_numbers(current[2], parse_percent(share))

        row += 1

    existing_keys = build_existing_keys(target_ws, [1, 2, 3, 7])
    for row_key, values in merchant_rows.items():
        if row_key not in existing_keys:
            report_date, warehouse, merchant_id, source_file = row_key
            target_ws.append([
                report_date,
                warehouse,
                merchant_id,
                values[0],
                values[1],
                values[2],
                source_file,
            ])
            existing_keys.add(row_key)


def append_self_pickup_merchant_share(source_ws, target_ws, source_file):
    report_date = extract_report_date(source_ws["A1"].value)
    if not report_date:
        raise ValueError(f"In sheet [{source_ws.title}], A1 does not contain a recognizable date")

    existing_keys = build_existing_keys(target_ws, [1, 2, 7])
    row = 3

    while True:
        merchant_id = clean_text(source_ws[f"A{row}"].value)
        merchant_name = clean_text(source_ws[f"B{row}"].value)
        atl_local = source_ws[f"C{row}"].value
        atl_total = source_ws[f"D{row}"].value
        atl_local_share = source_ws[f"E{row}"].value

        if all(v in (None, "") for v in [merchant_id, merchant_name, atl_local, atl_total, atl_local_share]):
            break

        row_key = (report_date, merchant_id, source_file)
        if row_key not in existing_keys:
            target_ws.append([
                report_date,
                merchant_id,
                merchant_name,
                parse_int(atl_local),
                parse_int(atl_total),
                parse_percent(atl_local_share),
                source_file,
            ])
            existing_keys.add(row_key)

        row += 1


# =========================
# Export merchant-only Excel
# =========================
def copy_sheet_values_and_format(source_ws, target_ws, percent_cols=None):
    percent_cols = percent_cols or []

    for row in source_ws.iter_rows(values_only=True):
        target_ws.append(list(row))

    for col_idx in percent_cols:
        percent_to_excel_number_format(target_ws, col_idx)

    auto_fit_basic(target_ws)


def export_merchant_only_workbook(source_wb, output_path):
    merchant_only_wb = Workbook()
    default_sheet = merchant_only_wb.active
    merchant_only_wb.remove(default_sheet)

    region_ws_new = merchant_only_wb.create_sheet("region_merchant_share")
    atl_ws_new = merchant_only_wb.create_sheet("atl_merchant_share")
    self_pickup_ws_new = merchant_only_wb.create_sheet("self_pickup_merchant_share")

    copy_sheet_values_and_format(source_wb["region_merchant_share"], region_ws_new, percent_cols=[6])
    copy_sheet_values_and_format(source_wb["atl_merchant_share"], atl_ws_new, percent_cols=[6])
    copy_sheet_values_and_format(source_wb["self_pickup_merchant_share"], self_pickup_ws_new, percent_cols=[6])

    output_file = Path(output_path)
    output_file.parent.mkdir(parents=True, exist_ok=True)
    merchant_only_wb.save(output_file)


# =========================
# Main program
# =========================
def main():
    source_file = resolve_source_file(EXCEL_PATH)
    if not source_file.exists():
        raise FileNotFoundError(f"Raw Excel file not found: {source_file}")

    source_wb = load_workbook(source_file, data_only=True)
    output_wb = open_or_create_output_workbook(OUTPUT_PATH)

    summary_ws = output_wb["self_pickup_summary"]
    region_ws = output_wb["self_pickup_region_share"]
    region_merchant_ws = output_wb["region_merchant_share"]
    atl_merchant_ws = output_wb["atl_merchant_share"]
    self_pickup_merchant_ws = output_wb["self_pickup_merchant_share"]

    append_self_pickup_sheet(source_wb["\u81ea\u63d0\u8d27\u5360\u6bd4"], summary_ws, region_ws, source_file.name)
    append_merchant_sheet(source_wb["\u5927\u533a\u5546\u5bb6\u5360\u6bd4"], region_merchant_ws, source_file.name)
    append_merchant_sheet(source_wb["ATL\u5546\u5bb6\u5360\u6bd4"], atl_merchant_ws, source_file.name)
    if "\u81ea\u63d0\u8d27\u5546\u5bb6\u5360\u6bd4" in source_wb.sheetnames:
        append_self_pickup_merchant_share(source_wb["\u81ea\u63d0\u8d27\u5546\u5bb6\u5360\u6bd4"], self_pickup_merchant_ws, source_file.name)

    percent_to_excel_number_format(summary_ws, 5)
    percent_to_excel_number_format(region_ws, 4)
    percent_to_excel_number_format(region_ws, 5)
    percent_to_excel_number_format(region_ws, 6)
    percent_to_excel_number_format(region_merchant_ws, 6)
    percent_to_excel_number_format(atl_merchant_ws, 6)
    percent_to_excel_number_format(self_pickup_merchant_ws, 6)

    for ws in [summary_ws, region_ws, region_merchant_ws, atl_merchant_ws, self_pickup_merchant_ws]:
        auto_fit_basic(ws)

    Path(OUTPUT_PATH).parent.mkdir(parents=True, exist_ok=True)
    output_wb.save(OUTPUT_PATH)

    # Also export a merchant-only workbook.
    export_merchant_only_workbook(output_wb, MERCHANT_ONLY_OUTPUT_PATH)

    print("Cleaning complete")
    print(f"Raw file: {source_file}")
    print(f"Main output file: {OUTPUT_PATH}")
    print(f"Merchant-only output file: {MERCHANT_ONLY_OUTPUT_PATH}")
    print("Sheets in main output file:")
    for ws in output_wb.worksheets:
        print(f"- {ws.title}: {ws.max_row - 1} data rows")


if __name__ == "__main__":
    main()
