"""
BOM Production Automation — Streamlit Web App
"""

import io
import os
import re
import sys
import tempfile

import streamlit as st
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    from openpyxl.drawing.image import Image as ExcelImage
    from PIL import Image as PILImage
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False


# =========================================================
# SETTINGS
# =========================================================

BOM_START_ROW     = 3
BOM_CODE_COL      = 1
BOM_DESCRIPTION_COL = 2
BOM_QTY_COL       = 5
BOM_UNIT_QTY_CELL = "E2"

LOG_HEADER_ROW    = 3
LOG_START_ROW     = 4
LOG_CODE_COL      = 1

SCHEDULE_HEADER_ROW = 7
SCHEDULE_DATA_ROW   = 8

NUMBER_FORMAT = '# ##0;-# ##0;-'


# =========================================================
# COMMON FUNCTIONS  (логика без изменений)
# =========================================================

def clean_code(value: Any) -> Optional[str]:
    if value is None:
        return None
    text = str(value).replace("\u00a0", " ").strip().upper()
    text = re.sub(r"\s+", " ", text)
    if text in ("", "NONE", "NAN"):
        return None
    return text

def to_number(value: Any) -> float:
    if value is None:
        return 0
    if isinstance(value, (int, float)):
        return value
    text = str(value).replace(",", ".").strip()
    if text in ("", "-"):
        return 0
    try:
        return float(text)
    except ValueError:
        return 0

def get_drawing_code(part_code: Any) -> Optional[str]:
    code = clean_code(part_code)
    if code is None:
        return None
    return code[:6]

def safe_sheet_title(title: str, existing: Optional[set] = None) -> str:
    if existing is None:
        existing = set()
    title = re.sub(r"[\\/*?:\[\]]", "-", str(title)).strip()
    title = title[:31] if title else "Sheet"
    base = title
    counter = 1
    while title in existing:
        suffix = f"_{counter}"
        title = base[:31 - len(suffix)] + suffix
        counter += 1
    existing.add(title)
    return title

def auto_width(ws, min_width: int = 8, max_width: int = 45) -> None:
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        max_len = 0
        for cell in ws[letter]:
            if cell.value is not None:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[letter].width = max(min_width, min(max_width, max_len + 2))

def style_header_row(ws, row: int = 1, fill_color: str = "D9EAF7") -> None:
    fill = PatternFill("solid", fgColor=fill_color)
    thin = Side(style="thin", color="B7B7B7")
    for cell in ws[row]:
        cell.font = Font(bold=True)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=thin)

def apply_schedule_row_heights(ws) -> None:
    for row_idx in range(1, 7):
        ws.row_dimensions[row_idx].height = 20
    last_row = max(ws.max_row, SCHEDULE_DATA_ROW)
    for row_idx in range(7, last_row + 1):
        ws.row_dimensions[row_idx].height = 15

def create_production_schedule_header(ws, last_filled_col: int) -> None:
    thin_bottom = Side(style="thin", color="000000")
    bottom_border = Border(bottom=thin_bottom)

    ws.column_dimensions["A"].width = max(ws.column_dimensions["A"].width or 0, 16)
    ws.column_dimensions["B"].width = max(ws.column_dimensions["B"].width or 0, 28)

    for row_idx, label in [(4, "ZONE:"), (5, "FABRICATOR :"), (6, "FAB TYPE :")]:
        cell = ws.cell(row_idx, 1)
        cell.value = label
        cell.alignment = Alignment(horizontal="right", vertical="center")
        cell.font = Font(name="Arial", size=10)
        value_cell = ws.cell(row_idx, 2)
        value_cell.font = Font(name="Arial", size=12, bold=True)
        value_cell.border = bottom_border
        value_cell.alignment = Alignment(horizontal="left", vertical="center")

    label_col = max(7, last_filled_col - 3)
    value_start_col = label_col + 1
    value_end_col = max(value_start_col, last_filled_col)

    for row_idx, label in [(1, "Schedule No:"), (2, "Date Issued:"), (3, "Date Required:"), (4, "Project:")]:
        label_cell = ws.cell(row_idx, label_col)
        label_cell.value = label
        label_cell.alignment = Alignment(horizontal="right", vertical="center")
        label_cell.font = Font(name="Arial", size=10)
        merge_range = f"{get_column_letter(value_start_col)}{row_idx}:{get_column_letter(value_end_col)}{row_idx}"
        try:
            ws.merge_cells(merge_range)
        except ValueError:
            pass
        for col_idx in range(value_start_col, value_end_col + 1):
            c = ws.cell(row_idx, col_idx)
            c.border = bottom_border
            c.font = Font(name="Arial", size=12, bold=True)
            c.alignment = Alignment(horizontal="center", vertical="center")

    apply_schedule_row_heights(ws)

def apply_number_format(ws) -> None:
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = NUMBER_FORMAT

def apply_autofilter(ws, header_row: int = 1) -> None:
    if ws.max_row >= header_row and ws.max_column >= 1:
        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(ws.max_column)}{ws.max_row}"

def write_matrix(ws, rows: List[List[Any]]) -> None:
    for r_idx, row in enumerate(rows, start=1):
        for c_idx, value in enumerate(row, start=1):
            ws.cell(r_idx, c_idx, value)


# =========================================================
# BOM LOGIC
# =========================================================

def read_bom_workbook(bom_bytes: bytes):
    wb = load_workbook(io.BytesIO(bom_bytes), data_only=True)
    bom_rows, descriptions, unit_qty, warnings = [], {}, {}, []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        unit_qty[sheet_name] = ws[BOM_UNIT_QTY_CELL].value
        seen_in_sheet = {}

        for row_idx in range(BOM_START_ROW, ws.max_row + 1):
            raw_code = ws.cell(row_idx, BOM_CODE_COL).value
            code = clean_code(raw_code)
            description = ws.cell(row_idx, BOM_DESCRIPTION_COL).value
            raw_qty = ws.cell(row_idx, BOM_QTY_COL).value
            qty = to_number(raw_qty)

            if code is None:
                if description not in (None, "") or raw_qty not in (None, ""):
                    warnings.append([sheet_name, row_idx, "EMPTY_CODE_WITH_DATA", raw_code, description, raw_qty])
                continue

            if str(raw_code).strip().upper() != code:
                warnings.append([sheet_name, row_idx, "CODE_NORMALIZED", raw_code, code, raw_qty])
            if qty == 0 and raw_qty not in (None, "", 0, "0", "-"):
                warnings.append([sheet_name, row_idx, "QTY_NOT_NUMERIC", raw_code, description, raw_qty])

            seen_in_sheet[code] = seen_in_sheet.get(code, 0) + 1
            if code not in descriptions:
                descriptions[code] = "" if description is None else str(description).strip()

            bom_rows.append({"sheet": sheet_name, "row": row_idx, "code": code,
                             "description": descriptions.get(code, ""), "qty": qty})

        for code, count in seen_in_sheet.items():
            if count > 1:
                warnings.append([sheet_name, "", "DUPLICATE_CODE_IN_BOM_SHEET", code, "count", count])

    return bom_rows, descriptions, unit_qty, warnings

def build_summary(bom_rows):
    summary = {}
    for row in bom_rows:
        summary[row["code"]] = summary.get(row["code"], 0) + row["qty"]
    return summary

def build_unit_matrix(bom_rows, descriptions, unit_qty):
    codes = sorted(descriptions.keys())
    units = list(unit_qty.keys())
    qty_by_code_unit = {}
    for row in bom_rows:
        key = (row["code"], row["sheet"])
        qty_by_code_unit[key] = qty_by_code_unit.get(key, 0) + row["qty"]
    rows = [["", "", "UNITS QTY"] + [unit_qty.get(u) for u in units],
            ["REF NUMBER", "DESCRIPTION", "TOTAL"] + units]
    for code in codes:
        qtys = [qty_by_code_unit.get((code, u), 0) for u in units]
        rows.append([code, descriptions.get(code, ""), sum(qtys)] + qtys)
    return rows

def create_combined_workbook(bom_bytes: bytes):
    bom_rows, descriptions, unit_qty, warnings = read_bom_workbook(bom_bytes)
    summary = build_summary(bom_rows)
    units_matrix = build_unit_matrix(bom_rows, descriptions, unit_qty)
    parts_matrix = list(map(list, zip(*units_matrix))) if units_matrix else []

    wb = Workbook()
    ws_units = wb.active
    ws_units.title = "Units"
    write_matrix(ws_units, units_matrix)
    ws_units.freeze_panes = "D3"
    style_header_row(ws_units, 2)
    ws_units["C1"].font = Font(bold=True)
    apply_autofilter(ws_units, 2)
    apply_number_format(ws_units)
    auto_width(ws_units)

    ws_parts = wb.create_sheet("Parts")
    write_matrix(ws_parts, parts_matrix)
    ws_parts.freeze_panes = "C3"
    style_header_row(ws_parts, 1)
    apply_autofilter(ws_parts, 1)
    apply_number_format(ws_parts)
    auto_width(ws_parts)

    ws_summary = wb.create_sheet("Summary All")
    rows = [["REF NUMBER", "DESCRIPTION", "TOTAL QTY"]]
    for code in sorted(summary.keys()):
        rows.append([code, descriptions.get(code, ""), summary[code]])
    write_matrix(ws_summary, rows)
    ws_summary.freeze_panes = "A2"
    style_header_row(ws_summary, 1)
    apply_autofilter(ws_summary, 1)
    apply_number_format(ws_summary)
    auto_width(ws_summary)

    ws_checks = wb.create_sheet("Checks")
    check_rows = [["Sheet", "Row", "Issue", "Value 1", "Value 2", "Value 3"]]
    check_rows.extend(warnings)
    if len(check_rows) == 1:
        check_rows.append(["OK", "", "No BOM warnings found", "", "", ""])
    write_matrix(ws_checks, check_rows)
    ws_checks.freeze_panes = "A2"
    style_header_row(ws_checks, 1, fill_color="FFF2CC")
    apply_autofilter(ws_checks, 1)
    auto_width(ws_checks)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue(), summary, descriptions


# =========================================================
# LOG / PRODUCTION SCHEDULE LOGIC
# =========================================================

def get_log_sheet_names(log_bytes: bytes) -> List[str]:
    wb = load_workbook(io.BytesIO(log_bytes), read_only=True, data_only=True)
    return wb.sheetnames

def get_used_log_columns(ws) -> List[int]:
    valid_columns = []
    for col_idx in range(1, ws.max_column + 1):
        header = ws.cell(LOG_HEADER_ROW, col_idx).value
        header_has_value = header is not None and str(header).strip() != ""
        data_has_value = False
        if not header_has_value:
            for row_idx in range(LOG_START_ROW, ws.max_row + 1):
                value = ws.cell(row_idx, col_idx).value
                if value is not None and str(value).strip() != "":
                    data_has_value = True
                    break
        if header_has_value or data_has_value:
            valid_columns.append(col_idx)
    return valid_columns

def read_log_sheet(log_bytes: bytes, sheet_name: str):
    wb = load_workbook(io.BytesIO(log_bytes), data_only=False)
    ws = wb[sheet_name]
    valid_columns = get_used_log_columns(ws)

    headers = []
    for col_idx in valid_columns:
        header = ws.cell(LOG_HEADER_ROW, col_idx).value
        if header is None or str(header).strip() == "":
            header = f"Column {col_idx}"
        headers.append(str(header).strip())
    headers.append("QTY")

    rows, code_to_index, warnings = [], {}, []

    for row_idx in range(LOG_START_ROW, ws.max_row + 1):
        raw_code = ws.cell(row_idx, LOG_CODE_COL).value
        code = clean_code(raw_code)
        if code is None:
            continue
        row_values = [ws.cell(row_idx, col_idx).value for col_idx in valid_columns]
        try:
            code_position = valid_columns.index(LOG_CODE_COL)
            row_values[code_position] = code
        except ValueError:
            warnings.append([sheet_name, row_idx, "LOG_CODE_COLUMN_NOT_IN_VALID_COLUMNS", raw_code, "", ""])
        row_values.append(0)
        if code in code_to_index:
            warnings.append([sheet_name, row_idx, "DUPLICATE_CODE_IN_LOG", code, "", ""])
        else:
            code_to_index[code] = len(rows)
        if raw_code is not None and str(raw_code).strip().upper() != code:
            warnings.append([sheet_name, row_idx, "LOG_CODE_NORMALIZED", raw_code, code, ""])
        rows.append(row_values)

    return rows, headers, code_to_index, warnings, valid_columns

def create_schedule_sheet_from_log(out_wb, log_bytes, log_sheet_name, summary, descriptions, existing_titles):
    log_rows, headers, code_to_index, log_warnings, valid_columns = read_log_sheet(log_bytes, log_sheet_name)
    log_codes = set(code_to_index.keys())
    total_matched_qty = 0
    matched_codes = []

    for code, qty in summary.items():
        if code in code_to_index:
            log_rows[code_to_index[code]][-1] = qty
            total_matched_qty += qty
            matched_codes.append(code)

    schedule_rows = [row for row in log_rows if to_number(row[-1]) != 0]
    sheet_title = safe_sheet_title(log_sheet_name, existing_titles)
    ws = out_wb.create_sheet(sheet_title)
    max_columns = len(headers)

    create_production_schedule_header(ws, max_columns)

    for col_idx, header in enumerate(headers, start=1):
        ws.cell(SCHEDULE_HEADER_ROW, col_idx).value = header
    qty_col = max_columns
    ws.cell(SCHEDULE_HEADER_ROW, qty_col).value = "QTY"
    style_header_row(ws, SCHEDULE_HEADER_ROW)

    for row_idx, row in enumerate(schedule_rows, start=SCHEDULE_DATA_ROW):
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row_idx, col_idx, value)

    for row_idx in range(SCHEDULE_HEADER_ROW, ws.max_row + 1):
        for col_idx in range(3, ws.max_column + 1):
            ws.cell(row_idx, col_idx).alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = f"A{SCHEDULE_DATA_ROW}"
    apply_autofilter(ws, SCHEDULE_HEADER_ROW)
    apply_number_format(ws)
    auto_width(ws)
    ws.column_dimensions[get_column_letter(qty_col)].width = 12

    if schedule_rows:
        total_row = SCHEDULE_DATA_ROW + len(schedule_rows)
        ws.cell(total_row, qty_col - 1, "TOTAL")
        ws.cell(total_row, qty_col,
                f"=SUBTOTAL(9,{get_column_letter(qty_col)}{SCHEDULE_DATA_ROW}:{get_column_letter(qty_col)}{total_row - 1})")
        for col_idx in range(1, max_columns + 1):
            c = ws.cell(total_row, col_idx)
            c.font = Font(bold=True)
            c.border = Border(top=Side(style="thin"), bottom=Side(style="double"))

    apply_schedule_row_heights(ws)

    return {
        "log_sheet": log_sheet_name,
        "schedule_sheet": sheet_title,
        "matched_codes_count": len(matched_codes),
        "schedule_rows_count": len(schedule_rows),
        "total_matched_qty": total_matched_qty,
        "missing_from_this_log": sorted(c for c in summary if c not in log_codes),
        "unused_in_this_log": sorted(c for c in log_codes if c not in summary),
        "log_warnings": log_warnings,
        "valid_log_columns": valid_columns,
        "scheduled_codes": sorted(matched_codes),
    }

def create_drawing_codes_sheet(wb, reports, summary, descriptions):
    ws = wb.create_sheet("Drawing Codes")
    drawing_map = {}
    for rep in reports:
        log_sheet = rep.get("log_sheet", "")
        for part_code in rep.get("scheduled_codes", []):
            code = clean_code(part_code)
            drawing_code = get_drawing_code(code)
            if code is None or drawing_code is None:
                continue
            if drawing_code not in drawing_map:
                drawing_map[drawing_code] = {"parts": set(), "log_sheets": set(), "total_qty": 0}
            drawing_map[drawing_code]["parts"].add(code)
            drawing_map[drawing_code]["log_sheets"].add(log_sheet)
            drawing_map[drawing_code]["total_qty"] += to_number(summary.get(code, 0))

    rows = [["DRAWING CODE", "PART CODES", "PART COUNT", "TOTAL QTY", "LOG SHEETS"]]
    for drawing_code in sorted(drawing_map.keys()):
        item = drawing_map[drawing_code]
        rows.append([drawing_code, ", ".join(sorted(item["parts"])), len(item["parts"]),
                     item["total_qty"], ", ".join(sorted(item["log_sheets"]))])
    if len(rows) == 1:
        rows.append(["OK", "No scheduled part codes found", 0, 0, ""])

    write_matrix(ws, rows)
    style_header_row(ws, 1, fill_color="D9EAD3")
    ws.freeze_panes = "A2"
    apply_autofilter(ws, 1)
    apply_number_format(ws)
    auto_width(ws, max_width=80)

def create_production_schedule_workbook(log_bytes, selected_log_sheets, summary, descriptions):
    wb = Workbook()
    report_ws = wb.active
    report_ws.title = "Report"
    existing_titles = {"Report"}
    reports = []

    for sheet_name in selected_log_sheets:
        reports.append(create_schedule_sheet_from_log(
            wb, log_bytes, sheet_name, summary, descriptions, existing_titles))

    create_drawing_codes_sheet(wb, reports, summary, descriptions)
    existing_titles.add("Drawing Codes")

    report_rows = [["Production Schedule Report"], [],
                   ["Selected LOG sheet", "Schedule sheet", "Matched codes", "Schedule rows", "Total QTY", "Used LOG columns"]]
    for rep in reports:
        report_rows.append([rep["log_sheet"], rep["schedule_sheet"], rep["matched_codes_count"],
                            rep["schedule_rows_count"], rep["total_matched_qty"],
                            ", ".join(str(c) for c in rep["valid_log_columns"])])
    write_matrix(report_ws, report_rows)
    report_ws["A1"].font = Font(bold=True, size=14)
    style_header_row(report_ws, 3)
    apply_number_format(report_ws)
    auto_width(report_ws)

    selected_log_codes = set()
    all_log_warnings = []
    for rep in reports:
        all_log_warnings.extend(rep["log_warnings"])
        _, _, code_to_index, _, _ = read_log_sheet(log_bytes, rep["log_sheet"])
        selected_log_codes.update(code_to_index.keys())

    missing_all = sorted(c for c in summary if c not in selected_log_codes)
    ws_missing = wb.create_sheet("Missing in Selected LOG")
    rows = [["REF NUMBER", "DESCRIPTION", "TOTAL QTY", "Issue"]]
    for code in missing_all:
        rows.append([code, descriptions.get(code, ""), summary.get(code, 0),
                     "Code exists in BOM but not in selected LOG sheets"])
    if len(rows) == 1:
        rows.append(["OK", "", "", "All BOM codes were found in selected LOG sheets"])
    write_matrix(ws_missing, rows)
    style_header_row(ws_missing, 1, fill_color="F4CCCC")
    ws_missing.freeze_panes = "A2"
    apply_autofilter(ws_missing, 1)
    apply_number_format(ws_missing)
    auto_width(ws_missing)

    ws_summary = wb.create_sheet("BOM Summary")
    rows = [["REF NUMBER", "DESCRIPTION", "TOTAL QTY"]]
    for code in sorted(summary.keys()):
        rows.append([code, descriptions.get(code, ""), summary[code]])
    write_matrix(ws_summary, rows)
    style_header_row(ws_summary, 1)
    ws_summary.freeze_panes = "A2"
    apply_autofilter(ws_summary, 1)
    apply_number_format(ws_summary)
    auto_width(ws_summary)

    ws_warn = wb.create_sheet("LOG Checks")
    rows = [["LOG Sheet", "Row", "Issue", "Value 1", "Value 2", "Value 3"]]
    rows.extend(all_log_warnings)
    if len(rows) == 1:
        rows.append(["OK", "", "No LOG warnings found", "", "", ""])
    write_matrix(ws_warn, rows)
    style_header_row(ws_warn, 1, fill_color="FFF2CC")
    ws_warn.freeze_panes = "A2"
    apply_autofilter(ws_warn, 1)
    auto_width(ws_warn)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue(), reports


# =========================================================
# STREAMLIT UI
# =========================================================

st.set_page_config(
    page_title="BOM Production Automation",
    page_icon="⚙️",
    layout="centered",
)

st.title("⚙️ BOM Production Automation")
st.markdown("Automates **BOM → Combined BOM → Production Schedule** workflow")
st.divider()

# ── Step 1: BOM file ──────────────────────────────────────
st.subheader("📂 Step 1 — Upload BOM file")
bom_file = st.file_uploader("Multi-sheet BOM (.xlsx / .xlsm)", type=["xlsx", "xlsm"], key="bom")

# ── Step 2: LOG file ──────────────────────────────────────
st.subheader("📂 Step 2 — Upload LOG file")
log_file = st.file_uploader("LOG file (.xlsx / .xlsm)", type=["xlsx", "xlsm"], key="log")

# ── Step 3: Sheet selection ───────────────────────────────
selected_sheets = []
if log_file is not None:
    st.subheader("📋 Step 3 — Select LOG sheets")
    try:
        log_bytes = log_file.read()
        log_file.seek(0)
        sheet_names = get_log_sheet_names(log_bytes)
        selected_sheets = st.multiselect(
            f"Found {len(sheet_names)} sheets — select one or more:",
            options=sheet_names,
            default=sheet_names,
        )
    except Exception as e:
        st.error(f"❌ Cannot read LOG file: {e}")

st.divider()

# ── RUN ───────────────────────────────────────────────────
run_disabled = not (bom_file and log_file and selected_sheets)
if st.button("▶ Run", type="primary", disabled=run_disabled, use_container_width=True):
    try:
        bom_bytes = bom_file.read()
        log_bytes = log_file.read()

        with st.spinner("Creating Combined BOM..."):
            combined_bytes, summary, descriptions = create_combined_workbook(bom_bytes)

        with st.spinner("Creating Production Schedule..."):
            schedule_bytes, reports = create_production_schedule_workbook(
                log_bytes, selected_sheets, summary, descriptions)

        st.success("✅ Done! Your files are ready to download.")
        st.divider()

        col1, col2 = st.columns(2)
        with col1:
            st.download_button(
                label="📊 Download Combined BOM",
                data=combined_bytes,
                file_name="Combined_BOM.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        with col2:
            st.download_button(
                label="📋 Download Production Schedule",
                data=schedule_bytes,
                file_name="Production_Schedule.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

        # Summary stats
        st.divider()
        st.subheader("📈 Summary")
        cols = st.columns(len(reports)) if reports else []
        for i, rep in enumerate(reports):
            with cols[i]:
                st.metric(rep["log_sheet"], f"{rep['schedule_rows_count']} rows")
                st.caption(f"Matched: {rep['matched_codes_count']} codes | QTY: {rep['total_matched_qty']:.0f}")

    except Exception as e:
        st.error(f"❌ Error: {e}")

elif run_disabled:
    missing = []
    if not bom_file:
        missing.append("BOM file")
    if not log_file:
        missing.append("LOG file")
    if log_file and not selected_sheets:
        missing.append("at least one LOG sheet")
    if missing:
        st.info(f"ℹ️ Please upload: {', '.join(missing)}")

st.divider()
st.caption("BOM Production Automation · Built with Streamlit")
