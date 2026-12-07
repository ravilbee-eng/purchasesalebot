import os
import asyncio
import shutil
import zipfile
import tempfile
import logging
from datetime import datetime, timedelta, timezone
from io import BytesIO
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# Enable logging in Local UTC+7 (+07:00) before importing flowchart_pdf so font logs appear
LOCAL_TZ = timezone(timedelta(hours=7))
logging.Formatter.converter = lambda *args: datetime.now(LOCAL_TZ).timetuple()
logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s", level=logging.INFO
)
logger = logging.getLogger(__name__)

from flowchart_pdf import (
    _extract_company_name,
    build_fake_match_set,
    extract_purchase_sale_summary,
    generate_flowchart_pdf,
    normalize_tin_9,
)

from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup, BotCommand, MenuButtonCommands
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    CallbackQueryHandler,
    ContextTypes,
    filters,
)

# --- YOUR TELEGRAM BOT TOKEN ---
BOT_TOKEN = os.environ["BOT_TOKEN"]

EXCEL_EXTENSIONS = (".xls", ".xlsx", ".xlsm")

# --- EXCEL HEADERS ---
PUR_HEADERS = [
    "No", "Date", "Invoice#", "Type", "TIN/BIN", "Supplier Name",
    "Total Amount", "Taxable Amount", "Non-Taxable Purchase",
    "VAT 0%", "VAT 10% (Local Purchase)", "Import 10%", "Non-Creditable",
    "Local Purchase (State)", "Import 10% (State)", "Description",
    "Status", "Year", "Month", "Taxable/Non-Taxable Purchase"
]

SALE_HEADERS = [
    "No", "Date", "Invoice#", "Notice of Credit", "Type", "TIN/BIN",
    "Customer Name", "Total Amount", "Taxable Amount", "Non-Taxable Sale",
    "VAT 0%", "VAT 10% (Local Sale)", "VAT Export", "VAT (State)",
    "VAT (Treasury)", "PLT", "Excise Tax (Product)", "Excise Tax (Service)",
    "Accommodation Tax", "PPT Rate", "Remark", "Description",
    "Status", "Year", "Month", "Taxable/Non-Taxable Sale"
]


def clean_title(raw_title: str) -> str:
    if not raw_title or not isinstance(raw_title, str):
        return ""
    space_idx = raw_title.find(" ")
    dash_idx = raw_title.find("-")
    if space_idx != -1 and dash_idx != -1 and len(raw_title) > (dash_idx + 5):
        left_part = raw_title[: space_idx + 1]
        right_part = raw_title[dash_idx + 5:]
        return f"{left_part}{right_part}".strip()
    return raw_title.strip()


def extract_pivot_metadata(df: pd.DataFrame, sheet_type: str) -> dict:
    """
    Extracts sorted unique years and unique (Entity Name, TIN/BIN) pairs
    sorted by total amount descending, matching the PivotTable layout.
    """
    dates = pd.to_datetime(df.iloc[:, 1], dayfirst=True, format="mixed", errors="coerce")
    years = sorted(dates.dropna().dt.year.astype(int).unique().tolist())

    if sheet_type == "PURCHASE":
        tin_col, name_col = 4, 5
        amt_series = (
            pd.to_numeric(df.iloc[:, 7], errors="coerce").fillna(0)
            +pd.to_numeric(df.iloc[:, 8], errors="coerce").fillna(0)
        )
    else:
        tin_col, name_col = 5, 6
        amt_series = (
            pd.to_numeric(df.iloc[:, 8], errors="coerce").fillna(0)
            +pd.to_numeric(df.iloc[:, 9], errors="coerce").fillna(0)
        )

    temp = pd.DataFrame({
        "name": df.iloc[:, name_col].fillna("").astype(str).str.strip(),
        "tin": df.iloc[:, tin_col].fillna("").astype(str).str.strip(),
        "amt": amt_series,
    })

    temp = temp[(temp["name"] != "") | (temp["tin"] != "")].copy()
    if temp.empty or not years:
        return {"years": [], "entities": []}

    # Group case-insensitively to match Excel SUMIFS (which is case-insensitive, e.g. GC000001 vs Gc000001)
    temp["name_key"] = temp["name"].str.upper()
    temp["tin_key"] = temp["tin"].str.upper()

    grouped = (
        temp.groupby(["name_key", "tin_key"], as_index=False)
        .agg(amt=("amt", "sum"), name=("name", "first"), tin=("tin", "first"))
    )
    name_totals = grouped.groupby("name_key")["amt"].transform("sum")
    grouped["name_total"] = name_totals

    grouped = grouped.sort_values(
        by=["name_total", "name_key", "amt", "tin_key"],
        ascending=[False, True, False, True],
    )

    entities = list(zip(grouped["name"], grouped["tin"]))
    return {"years": years, "entities": entities}


def build_summary_sheets(wb: openpyxl.Workbook, sheet_meta: dict, fake_list: list | None=None):
    """
    Creates dedicated Pivot-style Summary tabs with active AutoFilter dropdowns
    on the table header rows (matching Excel PivotTable filter arrows).
    If fake_list is provided, also creates Summary_Buffer for matched buffer suppliers.
    """
    hdr_font = Font(name="Khmer OS Siemreap", size=10, bold=True, color="000000")
    data_font = Font(name="Khmer OS Siemreap", size=10, color="000000")
    tot_font = Font(name="Khmer OS Siemreap", size=10, bold=True, color="000000")
    pivot_blue_fill = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")

    thin = Side(style="thin", color="000000")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)

    insert_idx = 0

    # --- 1. PURCHASE SUMMARY SHEETS ---
    pur_sheets = [
        (name, meta) for name, meta in sheet_meta.items()
        if meta["type"] == "PURCHASE" and meta["years"] and meta["entities"]
    ]
    for sh_name, meta in pur_sheets:
        tab_title = "Summary_Purchase" if len(pur_sheets) == 1 else f"Sum_{sh_name}"[:31]
        ws = wb.create_sheet(title=tab_title, index=insert_idx)
        insert_idx += 1
        ws.views.sheetView[0].showGridLines = True

        end_row, end_col_let = _write_pivot_block(
            ws=ws,
            start_row=1,
            sh_name=sh_name,
            last_r=meta["last_row"],
            years=meta["years"],
            entities=meta["entities"],
            value_label="Sum of Taxable/Non-Taxable Purchase",
            entity_label="Supplier Name",
            sum_col_letter="T",  # Taxable/Non-Taxable Purchase
            entity_col_letter="F",  # Supplier Name
            tin_col_letter="E",  # TIN/BIN
            year_col_letter="R",  # Year
            hdr_font=hdr_font,
            data_font=data_font,
            tot_font=tot_font,
            pivot_blue_fill=pivot_blue_fill,
            cell_border=cell_border,
        )

        # Enable AutoFilter dropdowns on Row 2 (header row) through the last data row (excluding Grand Total row)
        last_data_row = end_row - 1
        ws.auto_filter.ref = f"A2:{end_col_let}{last_data_row}"
        _autofit_columns(ws)

    # --- 2. SALE SUMMARY SHEETS ---
    sale_sheets = [
        (name, meta) for name, meta in sheet_meta.items()
        if meta["type"] == "SALE" and meta["years"] and meta["entities"]
    ]
    for sh_name, meta in sale_sheets:
        tab_title = "Summary_Sale" if len(sale_sheets) == 1 else f"Sum_{sh_name}"[:31]
        ws = wb.create_sheet(title=tab_title, index=insert_idx)
        insert_idx += 1
        ws.views.sheetView[0].showGridLines = True

        end_row, end_col_let = _write_pivot_block(
            ws=ws,
            start_row=1,
            sh_name=sh_name,
            last_r=meta["last_row"],
            years=meta["years"],
            entities=meta["entities"],
            value_label="Sum of Taxable/Non-Taxable Sale",
            entity_label="Customer Name",
            sum_col_letter="Z",  # Taxable/Non-Taxable Sale (col 26)
            entity_col_letter="G",  # Customer Name
            tin_col_letter="F",  # TIN/BIN
            year_col_letter="X",  # Year
            hdr_font=hdr_font,
            data_font=data_font,
            tot_font=tot_font,
            pivot_blue_fill=pivot_blue_fill,
            cell_border=cell_border,
        )

        # Enable AutoFilter dropdowns on Row 2 (header row) through the last data row (excluding Grand Total row)
        last_data_row = end_row - 1
        ws.auto_filter.ref = f"A2:{end_col_let}{last_data_row}"
        _autofit_columns(ws)

    # --- 3. BUFFER SUMMARY SHEETS (when fake_list is provided) ---
    if fake_list and pur_sheets:
        fake_set = build_fake_match_set(fake_list)

        if fake_set:
            for sh_name, meta in pur_sheets:
                buffer_entities = [
                    (ent_name, tin_val)
                    for ent_name, tin_val in meta["entities"]
                    if ent_name.strip().upper() in fake_set or normalize_tin_9(tin_val) in fake_set
                ]
                if not buffer_entities:
                    continue

                tab_title = "Summary_Buffer" if len(pur_sheets) == 1 else f"Buf_{sh_name}"[:31]
                ws = wb.create_sheet(title=tab_title, index=insert_idx)
                insert_idx += 1
                ws.views.sheetView[0].showGridLines = True

                end_row, end_col_let = _write_pivot_block(
                    ws=ws,
                    start_row=1,
                    sh_name=sh_name,
                    last_r=meta["last_row"],
                    years=meta["years"],
                    entities=buffer_entities,
                    value_label="Sum of Taxable/Non-Taxable Purchase (Buffers)",
                    entity_label="Buffer Supplier Name",
                    sum_col_letter="T",  # Taxable/Non-Taxable Purchase
                    entity_col_letter="F",  # Supplier Name
                    tin_col_letter="E",  # TIN/BIN
                    year_col_letter="R",  # Year
                    hdr_font=hdr_font,
                    data_font=data_font,
                    tot_font=tot_font,
                    pivot_blue_fill=pivot_blue_fill,
                    cell_border=cell_border,
                )

                last_data_row = end_row - 1
                ws.auto_filter.ref = f"A2:{end_col_let}{last_data_row}"
                _autofit_columns(ws)


def _autofit_columns(ws):
    for col_idx in range(1, ws.max_column + 1):
        col_let = get_column_letter(col_idx)
        max_len = 12
        for r_idx in range(1, ws.max_row + 1):
            val = ws.cell(row=r_idx, column=col_idx).value
            if val is not None and not str(val).startswith("="):
                max_len = max(max_len, len(str(val)))
        # Add extra padding (+6) so AutoFilter dropdown arrows do not overlap header text
        ws.column_dimensions[col_let].width = min(max_len + 6, 48)


def _write_pivot_block(
    ws,
    start_row: int,
    sh_name: str,
    last_r: int,
    years: list[int],
    entities: list[tuple[str, str]],
    value_label: str,
    entity_label: str,
    sum_col_letter: str,
    entity_col_letter: str,
    tin_col_letter: str,
    year_col_letter: str,
    hdr_font: Font,
    data_font: Font,
    tot_font: Font,
    pivot_blue_fill: PatternFill,
    cell_border: Border,
) -> tuple[int, str]:
    safe_sh = f"'{sh_name}'"
    total_cols = 3 + len(years)
    grand_total_col_idx = total_cols
    grand_total_col_let = get_column_letter(grand_total_col_idx)

    # --- Row 1: Top Pivot Banner ("Sum of ..." | "" | "Year" | ...) ---
    r1 = start_row
    ws.cell(row=r1, column=1, value=value_label).font = hdr_font
    ws.cell(row=r1, column=3, value="Year").font = hdr_font
    ws.cell(row=r1, column=3).alignment = Alignment(horizontal="left", vertical="center")

    for c_idx in range(1, total_cols + 1):
        cell = ws.cell(row=r1, column=c_idx)
        cell.fill = pivot_blue_fill
        cell.border = cell_border

    # --- Row 2: Column Headers (Supplier/Customer Name | TIN/BIN | 2024 | 2025 | ... | Grand Total) ---
    r2 = start_row + 1
    ws.cell(row=r2, column=1, value=entity_label).alignment = Alignment(horizontal="left", vertical="center")
    ws.cell(row=r2, column=2, value="TIN/BIN").alignment = Alignment(horizontal="left", vertical="center")

    for idx, yr in enumerate(years):
        c = ws.cell(row=r2, column=3 + idx, value=yr)
        c.alignment = Alignment(horizontal="right", vertical="center")

    gt_hdr = ws.cell(row=r2, column=grand_total_col_idx, value="Grand Total")
    gt_hdr.alignment = Alignment(horizontal="right", vertical="center")

    for c_idx in range(1, total_cols + 1):
        cell = ws.cell(row=r2, column=c_idx)
        cell.font = hdr_font
        cell.fill = pivot_blue_fill
        cell.border = cell_border

    # --- Data Rows ---
    data_start_row = start_row + 2
    curr_row = data_start_row
    prev_entity_name = None

    for ent_name, tin_val in entities:
        display_name = ent_name if ent_name != prev_entity_name else ""
        prev_entity_name = ent_name

        c_name = ws.cell(row=curr_row, column=1, value=display_name)
        c_name.font = data_font
        c_name.alignment = Alignment(horizontal="left", vertical="center")
        c_name.border = cell_border

        c_tin = ws.cell(row=curr_row, column=2, value=tin_val)
        c_tin.font = data_font
        c_tin.alignment = Alignment(horizontal="left", vertical="center")
        c_tin.border = cell_border

        escaped_name = (
            ent_name.replace("~", "~~")
            .replace("*", "~*")
            .replace("?", "~?")
            .replace('"', '""')
        )
        tin_criterion = f'$B{curr_row}' if tin_val else '""'

        for y_idx in range(len(years)):
            col_idx = 3 + y_idx
            yr_col_let = get_column_letter(col_idx)

            formula = (
                f'=SUMIFS({safe_sh}!${sum_col_letter}$3:${sum_col_letter}${last_r},'
                f'{safe_sh}!${entity_col_letter}$3:${entity_col_letter}${last_r},"{escaped_name}",'
                f'{safe_sh}!${tin_col_letter}$3:${tin_col_letter}${last_r},{tin_criterion},'
                f'{safe_sh}!${year_col_letter}$3:${year_col_letter}${last_r},{yr_col_let}${r2})'
            )
            c_val = ws.cell(row=curr_row, column=col_idx, value=formula)
            c_val.font = data_font
            c_val.alignment = Alignment(horizontal="right", vertical="center")
            c_val.border = cell_border
            c_val.number_format = "#,##0;(#,##0);\"\""

        first_yr_let = get_column_letter(3)
        last_yr_let = get_column_letter(2 + len(years))
        c_row_gt = ws.cell(
            row=curr_row,
            column=grand_total_col_idx,
            value=f"=SUM({first_yr_let}{curr_row}:{last_yr_let}{curr_row})"
        )
        c_row_gt.font = data_font
        c_row_gt.alignment = Alignment(horizontal="right", vertical="center")
        c_row_gt.border = cell_border
        c_row_gt.number_format = "#,##0;(#,##0);\"\""

        curr_row += 1

    data_end_row = curr_row - 1

    # --- Bottom Grand Total Row ---
    ws.cell(row=curr_row, column=1, value="Grand Total").alignment = Alignment(horizontal="left", vertical="center")
    ws.cell(row=curr_row, column=2, value="")

    for c_idx in range(3, total_cols + 1):
        col_let = get_column_letter(c_idx)
        c_tot = ws.cell(
            row=curr_row,
            column=c_idx,
            value=f"=SUBTOTAL(9,{col_let}{data_start_row}:{col_let}{data_end_row})"
        )
        c_tot.alignment = Alignment(horizontal="right", vertical="center")
        c_tot.number_format = "#,##0;(#,##0);\"\""

    for c_idx in range(1, total_cols + 1):
        cell = ws.cell(row=curr_row, column=c_idx)
        cell.font = tot_font
        cell.fill = pivot_blue_fill
        cell.border = cell_border

    return curr_row, grand_total_col_let


def read_merged_sheets(file_paths: list[str]) -> tuple[dict, int]:
    """Reads queued Excel files and groups data slices by sheet name."""
    merged_sheets = {}
    processed_count = 0

    for path in file_paths:
        excel_file = pd.ExcelFile(path)
        sh_name = excel_file.sheet_names[-1]
        raw_df = pd.read_excel(excel_file, sheet_name=sh_name, header=None)

        if raw_df.empty or len(raw_df) < 5:
            continue

        raw_a1 = str(raw_df.iloc[0, 0]) if pd.notna(raw_df.iloc[0, 0]) else ""

        if sh_name.upper().endswith("PURCHASE"):
            base_cols = 17
        elif sh_name.upper().endswith("SALE"):
            base_cols = 23
        else:
            base_cols = min(25, raw_df.shape[1])

        data_slice = raw_df.iloc[4:,:base_cols].copy()
        while data_slice.shape[1] < base_cols:
            data_slice[data_slice.shape[1]] = None

        data_slice = data_slice.dropna(subset=[0, 1], how="all")

        if sh_name not in merged_sheets:
            merged_sheets[sh_name] = {
                "title": clean_title(raw_a1),
                "frames": []
            }

        merged_sheets[sh_name]["frames"].append(data_slice)
        processed_count += 1

    if not merged_sheets:
        raise ValueError("No valid data rows found in the uploaded Excel files.")

    return merged_sheets, processed_count


def build_flowchart_pdf_from_files(
    file_paths: list[str],
    fake_list: list | None=None,
    sup_top_n: int=5,
) -> tuple[BytesIO, dict, int]:
    """Reads queued Excel files and generates a Purchase/Sale Flowchart PDF."""
    merged_sheets, processed_count = read_merged_sheets(file_paths)
    summary = extract_purchase_sale_summary(merged_sheets, fake_list=fake_list, sup_top_n=sup_top_n)
    pdf_stream = generate_flowchart_pdf(summary)
    return pdf_stream, summary, processed_count


def process_and_merge_files(
    file_paths: list[str],
    include_summary: bool=True,
    fake_list: list | None=None,
    return_title: bool=False,
) -> tuple:
    """Reads queued Excel files and returns an in-memory BytesIO master workbook."""
    merged_sheets, processed_count = read_merged_sheets(file_paths)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_font = Font(name="Khmer OS Siemreap", size=10, bold=True)
    data_font = Font(name="Khmer OS Siemreap", size=10)
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)
    thin_side = Side(style="thin", color="000000")
    header_border = Border(top=thin_side, bottom=thin_side)

    summary_meta = {}

    for sh_name, content in merged_sheets.items():
        clean_sh_name = sh_name[:31]
        ws = wb.create_sheet(title=clean_sh_name)
        ws.views.sheetView[0].showGridLines = True

        ws["A1"] = content["title"]
        ws["A1"].font = Font(name="Khmer OS Siemreap", size=11, bold=True)

        is_purchase = sh_name.upper().endswith("PURCHASE")
        is_sale = sh_name.upper().endswith("SALE")

        if is_purchase:
            headers = PUR_HEADERS
        elif is_sale:
            headers = SALE_HEADERS
        else:
            headers = [f"Column {idx+1}" for idx in range(25)]

        for col_idx, text in enumerate(headers, start=1):
            cell = ws.cell(row=2, column=col_idx, value=text)
            cell.font = header_font
            cell.alignment = header_alignment
            cell.border = header_border

        combined_df = pd.concat(content["frames"], ignore_index=True)

        start_row = 3
        text_clean_cols = {5, 6} if is_purchase else ({6, 7} if is_sale else set())
        num_clean_cols = {8, 9} if is_purchase else ({8, 9, 10} if is_sale else set())
        parsed_dates = pd.to_datetime(combined_df.iloc[:, 1], dayfirst=True, format="mixed", errors="coerce")

        for r_offset, row_values in enumerate(combined_df.itertuples(index=False)):
            excel_row = start_row + r_offset

            for c_idx, val in enumerate(row_values, start=1):
                if pd.isna(val):
                    clean_val = None
                elif c_idx in text_clean_cols:
                    s = str(val).strip()
                    clean_val = s if s else None
                elif c_idx in num_clean_cols and isinstance(val, str):
                    s = val.replace(",", "").strip()
                    if s in ("", "-"):
                        clean_val = None
                    else:
                        try:
                            clean_val = float(s)
                        except ValueError:
                            clean_val = val
                else:
                    clean_val = val
                cell = ws.cell(row=excel_row, column=c_idx, value=clean_val)
                cell.font = data_font
                cell.alignment = Alignment(wrap_text=False)

            dt_val = parsed_dates.iloc[r_offset]
            yr_fallback = int(dt_val.year) if pd.notna(dt_val) else '""'
            mo_fallback = int(dt_val.month) if pd.notna(dt_val) else '""'

            if is_purchase:
                yr_expr = f'IF(ISNUMBER(B{excel_row}),YEAR(B{excel_row}),IF(AND(ISTEXT(B{excel_row}),OR(MID(TRIM(B{excel_row}),5,1)="-",MID(TRIM(B{excel_row}),5,1)="/")),LEFT(TRIM(B{excel_row}),4),RIGHT(TRIM(B{excel_row}),4)))+0'
                mo_expr = f'IF(AND(ISTEXT(B{excel_row}),LEN(TRIM(B{excel_row}))=10),MID(TRIM(B{excel_row}),4,2),MONTH(B{excel_row}))+0'
                ws.cell(row=excel_row, column=18, value=f'=IFERROR({yr_expr},{yr_fallback})').font = data_font
                ws.cell(row=excel_row, column=19, value=f'=IFERROR({mo_expr},{mo_fallback})').font = data_font
                ws.cell(row=excel_row, column=20, value=f'=SUM(H{excel_row},I{excel_row})').font = data_font

            elif is_sale:
                yr_expr = f'IF(ISNUMBER(B{excel_row}),YEAR(B{excel_row}),IF(AND(ISTEXT(B{excel_row}),OR(MID(TRIM(B{excel_row}),5,1)="-",MID(TRIM(B{excel_row}),5,1)="/")),LEFT(TRIM(B{excel_row}),4),RIGHT(TRIM(B{excel_row}),4)))+0'
                mo_expr = f'IF(AND(ISTEXT(B{excel_row}),LEN(TRIM(B{excel_row}))=10),MID(TRIM(B{excel_row}),4,2),MONTH(B{excel_row}))+0'
                ws.cell(row=excel_row, column=24, value=f'=IFERROR({yr_expr},{yr_fallback})').font = data_font
                ws.cell(row=excel_row, column=25, value=f'=IFERROR({mo_expr},{mo_fallback})').font = data_font
                ws.cell(row=excel_row, column=26, value=f'=SUM(I{excel_row},J{excel_row})').font = data_font

        last_data_row = start_row + len(combined_df) - 1
        last_col_letter = get_column_letter(len(headers))
        ws.auto_filter.ref = f"A2:{last_col_letter}{last_data_row}"

        if is_purchase or is_sale:
            sh_type = "PURCHASE" if is_purchase else "SALE"
            pivot_info = extract_pivot_metadata(combined_df, sh_type)
            summary_meta[clean_sh_name] = {
                "type": sh_type,
                "last_row": last_data_row,
                "years": pivot_info["years"],
                "entities": pivot_info["entities"],
            }

        for col_idx in range(2, len(headers) + 1):
            col_letter = get_column_letter(col_idx)
            max_len = len(str(headers[col_idx - 1]))
            for row_idx in range(3, ws.max_row + 1):
                val = ws.cell(row=row_idx, column=col_idx).value
                if val is not None and not str(val).startswith("="):
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[col_letter].width = min(max_len + 5, 45)

    if include_summary and summary_meta:
        build_summary_sheets(wb, summary_meta, fake_list=fake_list)

    output_stream = BytesIO()
    wb.save(output_stream)
    output_stream.seek(0)
    if return_title:
        titles = [c["title"] for c in merged_sheets.values() if c.get("title")]
        company_title = _extract_company_name(titles[0]) if titles else ""
        return output_stream, processed_count, len(merged_sheets), company_title
    return output_stream, processed_count, len(merged_sheets)

# --- ZIP EXTRACTION HELPER ---


def parse_fake_list(file_path: str) -> list[dict]:
    """
    Reads a Fake_List.xlsx with columns: TIN/BIN (col 0 or 1) and Company Name (col 1 or 2).
    Returns list of {tin, name} dicts. Auto-detects header row and TIN/Name column indices.
    """
    try:
        df = pd.read_excel(file_path, header=None, dtype=str)
        df = df.dropna(how="all").reset_index(drop=True)
        if df.empty or df.shape[1] < 2:
            return []

        header_row = 0
        tin_col = 0
        name_col = 1

        for i, row in df.iterrows():
            cells = [str(v).strip().lower() if pd.notna(v) else "" for v in row.values]
            joined = " ".join(cells)
            if any(k in joined for k in ["tin", "bin", "tax"]):
                header_row = i + 1
                for c_idx, cell_txt in enumerate(cells):
                    if any(k in cell_txt for k in ["tin", "bin", "tax"]):
                        tin_col = c_idx
                        break
                # Pick name column (next column after tin_col, or look for name/company keyword)
                name_col = tin_col + 1 if tin_col + 1 < len(cells) else 0
                for c_idx, cell_txt in enumerate(cells):
                    if c_idx != tin_col and any(k in cell_txt for k in ["name", "company", "supplier", "នាម", "ឈ្មោះ"]):
                        name_col = c_idx
                        break
                break

        df = df.iloc[header_row:].reset_index(drop=True)
        if df.shape[1] <= max(tin_col, name_col):
            return []

        result = []
        for _, row in df.iterrows():
            tin = str(row.iloc[tin_col]).strip() if pd.notna(row.iloc[tin_col]) else ""
            name = str(row.iloc[name_col]).strip() if pd.notna(row.iloc[name_col]) else ""
            if not tin and not name:
                continue
            if tin.lower() in ("tin", "bin", "nan", "none", ""):
                tin = ""
            if name.lower() in ("nan", "none"):
                name = ""
            result.append({"tin": tin, "name": name})
        return result
    except Exception:
        return []


def extract_excel_from_zip(zip_path: str, session: dict) -> tuple[list[str], list[str]]:
    added = []
    skipped = []
    existing_names = {item["name"] for item in session["files"]}

    with zipfile.ZipFile(zip_path, "r") as zf:
        for member in sorted(zf.infolist(), key=lambda m: m.filename):
            if member.is_dir():
                continue

            parts = member.filename.split("/")
            if "__MACOSX" in parts:
                continue

            base_name = os.path.basename(member.filename)
            if not base_name or base_name.startswith(".") or base_name.startswith("~$"):
                continue

            if not base_name.lower().endswith(EXCEL_EXTENSIONS):
                continue

            if base_name in existing_names:
                skipped.append(base_name)
                continue

            dest_path = os.path.join(
                session["temp_dir"], f"{len(session['files'])}_{base_name}"
            )
            with zf.open(member) as source, open(dest_path, "wb") as target:
                shutil.copyfileobj(source, target)

            session["files"].append({"name": base_name, "path": dest_path})
            existing_names.add(base_name)
            added.append(base_name)

    return added, skipped

# --- TELEGRAM BOT HANDLERS ---


def get_user_session(context: ContextTypes.DEFAULT_TYPE) -> dict:
    if "files" not in context.user_data:
        context.user_data["files"] = []
    if "temp_dir" not in context.user_data or not os.path.exists(context.user_data["temp_dir"]):
        context.user_data["temp_dir"] = tempfile.mkdtemp(prefix="gdt_tax_")
    if "include_summary" not in context.user_data:
        context.user_data["include_summary"] = True
    if "pending_batch" not in context.user_data:
        context.user_data["pending_batch"] = {"added": [], "skipped": [], "errors": []}
    if "fake_list" not in context.user_data:
        context.user_data["fake_list"] = []  # list of {tin, name}
    if "sup_top_n" not in context.user_data:
        context.user_data["sup_top_n"] = 5
    if "pending_task" not in context.user_data:
        context.user_data["pending_task"] = None
    return context.user_data


def cleanup_user_session(context: ContextTypes.DEFAULT_TYPE):
    pending_task = context.user_data.get("pending_task")
    if pending_task and not pending_task.done():
        pending_task.cancel()
    context.user_data["pending_task"] = None
    context.user_data["pending_batch"] = {"added": [], "skipped": [], "errors": []}

    temp_dir = context.user_data.get("temp_dir")
    if temp_dir and os.path.exists(temp_dir):
        shutil.rmtree(temp_dir, ignore_errors=True)
    context.user_data["files"] = []
    context.user_data["fake_list"] = []
    context.user_data["sup_top_n"] = 5
    context.user_data["temp_dir"] = tempfile.mkdtemp(prefix="gdt_tax_")


def get_action_keyboard(
    include_summary: bool,
    has_fake_list: bool=False,
    sup_top_n: int=5,
) -> InlineKeyboardMarkup:
    summary_label = "✅Sum Tabs: ON" if include_summary else "❌Sum Tabs: OFF"
    fake_label = "🔴Buffer: Added" if has_fake_list else "⚪Buffer: Not Added"
    keyboard = [
        [InlineKeyboardButton("🚀 Merge & Export Workbook", callback_data="merge_now")],
        [InlineKeyboardButton("📊 Generate Flowchart PDF", callback_data="export_flowchart")],
    ]
    if has_fake_list:
        keyboard.append([
            InlineKeyboardButton("✅ Top 3 'Sup'" if sup_top_n == 3 else "Top 3 'Sup'", callback_data="set_top_3"),
            InlineKeyboardButton("✅ Top 5 'Sup'" if sup_top_n == 5 else "Top 5 'Sup'", callback_data="set_top_5"),
            InlineKeyboardButton("✅ Top 7 'Sup'" if sup_top_n == 7 else "Top 7 'Sup'", callback_data="set_top_7"),
        ])
    keyboard.extend([
        [
            InlineKeyboardButton(summary_label, callback_data="toggle_summary"),
            InlineKeyboardButton(fake_label, callback_data="clear_fake_list"),
        ],
        [InlineKeyboardButton("🗑️ Clear Queue", callback_data="clear_queue")],
    ])
    return InlineKeyboardMarkup(keyboard)


async def start_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    get_user_session(context)
    welcome_text = (
        "📊 *PURCHASE & SALE Excel Merger Bot*\n\n"
        "Send me your monthly *PURCHASE* and *SALE* Excel files (`.xlsx`, `.xls`, `.xlsm`) "
        "or `.zip` archive containing multiple Excel files.\n\n"
        "*Commands:*\n"
        "• /merge — Combine all queued files into `Merged_Tax_Report.xlsx`\n"
        "• /flowchart — Generate Purchase & Sale Flowchart PDF\n"
        "• /list — View currently queued files\n"
        "• /clear — Clear all queued files"
    )
    await update.message.reply_text(welcome_text, parse_mode="Markdown")


async def _send_batch_summary(
    chat_id: int, context: ContextTypes.DEFAULT_TYPE, delay: float=2.0
):
    """Waits until uploads pause, then sends a single summary reply."""
    try:
        await asyncio.sleep(delay)
    except asyncio.CancelledError:
        return

    session = get_user_session(context)
    batch = session["pending_batch"]
    added = batch["added"]
    skipped = batch["skipped"]
    errors = batch["errors"]
    session["pending_batch"] = {"added": [], "skipped": [], "errors": []}
    session["pending_task"] = None

    if not added and not skipped and not errors:
        return

    msg_parts = []
    if added:
        preview_list = "\n".join(
            f"  • `{name.replace('`', chr(39))}`" for name in added[:15]
        )
        if len(added) > 15:
            preview_list += f"\n  • _...and {len(added) - 15} more_"
        msg_parts.append(f"📥 Added *{len(added)}* file(s):\n{preview_list}")

    if skipped:
        msg_parts.append(f"ℹ️ Skipped *{len(skipped)}* duplicate file(s).")

    if errors:
        err_preview = "\n".join(f"  • {err}" for err in errors[:5])
        msg_parts.append(f"⚠️ Warnings:\n{err_preview}")

    total_count = len(session["files"])
    if total_count > 0:
        msg_parts.append(
            f"\n📦 Total files queued: *{total_count}*\n"
            "Send more files or tap below to proceed:"
        )
        await context.bot.send_message(
            chat_id=chat_id,
            text="\n".join(msg_parts),
            parse_mode="Markdown",
            reply_markup=get_action_keyboard(
                session["include_summary"],
                has_fake_list=bool(session.get("fake_list")),
                sup_top_n=session.get("sup_top_n", 5),
            ),
        )
    else:
        await context.bot.send_message(
            chat_id=chat_id,
            text="\n".join(msg_parts),
            parse_mode="Markdown",
        )


def _schedule_batch_reply(
    chat_id: int, context: ContextTypes.DEFAULT_TYPE, delay: float=2.0
):
    session = get_user_session(context)
    old_task = session.get("pending_task")
    if old_task and not old_task.done():
        old_task.cancel()
    session["pending_task"] = asyncio.create_task(
        _send_batch_summary(chat_id, context, delay=delay)
    )


async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    session = get_user_session(context)
    chat_id = update.effective_chat.id
    doc = update.message.document
    file_name = doc.file_name or "unknown"
    safe_name = file_name.replace("`", "'")
    lower_name = file_name.lower()

    # --- Detect Buffer/Fake list upload (filename contains "fake" or "buffer") ---
    is_fake_upload = any(kw in lower_name for kw in ("fake", "buffer", "buffers")) and lower_name.endswith(EXCEL_EXTENSIONS)
    if is_fake_upload:
        tg_file = await doc.get_file()
        fake_path = os.path.join(session["temp_dir"], f"fake_list_{file_name}")
        await tg_file.download_to_drive(fake_path)
        parsed = parse_fake_list(fake_path)
        session["fake_list"] = parsed
        count = len(parsed)
        has_fake = count > 0
        await update.message.reply_text(
            f"🔴 *Buffer List Loaded!*\n`{safe_name}` — *{count}* enterprise(s) flagged as buffers.\n"
            f"They will be highlighted red in the next Flowchart PDF export.\n"
            f"Choose *Top 3 / 5 / 7* below for Top Suppliers:",
            parse_mode="Markdown",
            reply_markup=get_action_keyboard(
                session["include_summary"],
                has_fake_list=has_fake,
                sup_top_n=session.get("sup_top_n", 5),
            ),
        )
        return

    if lower_name.endswith(".zip"):
        tg_file = await doc.get_file()
        zip_path = os.path.join(session["temp_dir"], f"archive_{len(session['files'])}_{file_name}")
        await tg_file.download_to_drive(zip_path)

        try:
            added, skipped = extract_excel_from_zip(zip_path, session)
        except zipfile.BadZipFile:
            session["pending_batch"]["errors"].append(
                f"`{safe_name}` is corrupted or not a valid ZIP archive."
            )
            _schedule_batch_reply(chat_id, context)
            return
        finally:
            if os.path.exists(zip_path):
                os.remove(zip_path)

        if not added and not skipped:
            session["pending_batch"]["errors"].append(
                f"No `.xlsx`, `.xls`, or `.xlsm` files found in `{safe_name}`."
            )
        else:
            session["pending_batch"]["added"].extend(added)
            session["pending_batch"]["skipped"].extend(skipped)

        _schedule_batch_reply(chat_id, context)
        return

    if not lower_name.endswith(EXCEL_EXTENSIONS):
        session["pending_batch"]["errors"].append(
            f"`{safe_name}` is not supported (use `.xlsx`, `.xls`, `.xlsm`, or `.zip`)."
        )
        _schedule_batch_reply(chat_id, context)
        return

    existing_names = {item["name"] for item in session["files"]}
    if file_name in existing_names:
        session["pending_batch"]["skipped"].append(file_name)
        _schedule_batch_reply(chat_id, context)
        return

    tg_file = await doc.get_file()
    local_path = os.path.join(session["temp_dir"], f"{len(session['files'])}_{file_name}")
    await tg_file.download_to_drive(local_path)

    session["files"].append({"name": file_name, "path": local_path})
    session["pending_batch"]["added"].append(file_name)
    _schedule_batch_reply(chat_id, context)


async def list_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    session = get_user_session(context)
    files = session["files"]
    if not files:
        await update.message.reply_text("📭 Your queue is currently empty. Send Excel or ZIP files to begin.")
        return

    file_lines = "\n".join(f"{idx + 1}. `{f['name']}`" for idx, f in enumerate(files))
    await update.message.reply_text(
        f"📋 *Queued Excel Workbooks ({len(files)}):*\n\n{file_lines}",
        parse_mode="Markdown",
        reply_markup=get_action_keyboard(
            session["include_summary"],
            has_fake_list=bool(session.get("fake_list")),
            sup_top_n=session.get("sup_top_n", 5),
        ),
    )


async def clear_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    cleanup_user_session(context)
    await update.message.reply_text("🗑️ All queued files cleared.")


async def execute_merge(chat_id: int, context: ContextTypes.DEFAULT_TYPE, status_msg):
    session = get_user_session(context)
    files = session["files"]

    if not files:
        await status_msg.edit_text("⚠️ No files in queue. Please send at least one Excel or ZIP file first.")
        return

    await status_msg.edit_text(f"⏳ Merging {len(files)} file(s) and generating Pivot Summaries...")

    try:
        file_paths = [f["path"] for f in files]
        include_summary = session["include_summary"]
        fake_list = session.get("fake_list") or []

        output_stream, processed_count, tab_count, company_title = await asyncio.to_thread(
            process_and_merge_files, file_paths, include_summary, fake_list, True
        )

        comp_line = f"🏢 `{company_title.replace('`', chr(39))}`\n" if company_title else ""
        summary_note = " + Summary tabs" if include_summary else ""
        caption = (
            f"✅ *Merge Complete!*\n"
            f"{comp_line}"
            f"Merged *{processed_count}* workbook(s) into *{tab_count}* master tab(s){summary_note}."
        )

        await context.bot.send_document(
            chat_id=chat_id,
            document=output_stream,
            filename="Merged_Tax_Report.xlsx",
            caption=caption,
            parse_mode="Markdown",
            write_timeout=120,
            read_timeout=60,
        )
        await status_msg.edit_text(
            f"✅ Merge Complete! ({len(files)} file(s) still queued — tap button below to proceed):",
            reply_markup=get_action_keyboard(
                session["include_summary"],
                has_fake_list=bool(session.get("fake_list")),
                sup_top_n=session.get("sup_top_n", 5),
            ),
        )

    except Exception as e:
        logger.exception("Merge failed")
        await status_msg.edit_text(f"❌ *Merging Error:*\n`{str(e)}`", parse_mode="Markdown")


async def merge_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    status_msg = await update.message.reply_text("⏳ Preparing merge...")
    await execute_merge(update.effective_chat.id, context, status_msg)


async def execute_flowchart(chat_id: int, context: ContextTypes.DEFAULT_TYPE, status_msg):
    session = get_user_session(context)
    files = session["files"]

    if not files:
        await status_msg.edit_text("⚠️ No files in queue. Please send at least one Excel or ZIP file first.")
        return

    await status_msg.edit_text(f"⏳ Generating Purchase & Sale Flowchart PDF from {len(files)} file(s)...")

    try:
        file_paths = [f["path"] for f in files]
        fake_list = session.get("fake_list") or []
        sup_top_n = session.get("sup_top_n", 5) if fake_list else 5
        pdf_stream, summary, processed_count = await asyncio.to_thread(
            build_flowchart_pdf_from_files, file_paths, fake_list, sup_top_n
        )

        pur = summary["purchase"]
        sal = summary["sale"]
        best_sup = None
        if pur["top5"] and pur.get("buffers"):
            best_sup = pur["top5"][0] if pur["top5"][0]["amount"] >= pur["buffers"][0]["amount"] else pur["buffers"][0]
        elif pur["top5"]:
            best_sup = pur["top5"][0]
        elif pur.get("buffers"):
            best_sup = pur["buffers"][0]
        top_sup = best_sup["name"].replace("`", "'") if best_sup else "—"
        top_cus = sal["top5"][0]["name"].replace("`", "'") if sal["top5"] else "—"
        buf_total_cnt = pur.get("buffers_total_count", len(pur.get("buffers", [])))
        total_suppliers = pur["entity_count"] + buf_total_cnt
        sup_cnt_text = (
            f"{total_suppliers} suppliers \"{pur['entity_count']} + {buf_total_cnt} buffers\""
            if buf_total_cnt
            else f"{pur['entity_count']} suppliers"
        )
        buf_note = f"\n• Total Buffer: `{pur['buffers_amount']:,.0f}` ({buf_total_cnt} entities)" if buf_total_cnt else ""

        comp_title = summary.get("company_title", "").replace("`", "'")
        comp_line = f"🏢 `{comp_title}`\n" if comp_title else ""
        caption = (
            f"📊 *Purchase & Sale Flowchart Summary*\n"
            f"{comp_line}"
            f"Processed *{processed_count}* workbook(s).\n"
            f"• Total Purchase: `{pur['total_amount']:,.0f}` ({sup_cnt_text})\n"
            f"• Total Sale: `{sal['total_amount']:,.0f}` ({sal['entity_count']} customers)\n"
            f"• #1 Supplier: `{top_sup}`\n"
            f"• #1 Customer: `{top_cus}`"
            f"{buf_note}"
        )

        await context.bot.send_document(
            chat_id=chat_id,
            document=pdf_stream,
            filename="Purchase_Sale_FlowChart.pdf",
            caption=caption,
            parse_mode="Markdown",
            write_timeout=120,
            read_timeout=60,
        )
        await status_msg.edit_text(
            f"✅ Flowchart PDF exported! ({len(files)} file(s) still queued — tap button below to proceed):",
            reply_markup=get_action_keyboard(
                session["include_summary"],
                has_fake_list=bool(session.get("fake_list")),
                sup_top_n=session.get("sup_top_n", 5),
            ),
        )

    except Exception as e:
        logger.exception("Flowchart PDF export failed")
        await status_msg.edit_text(f"❌ *Flowchart PDF Error:*\n`{str(e)}`", parse_mode="Markdown")


async def flowchart_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    status_msg = await update.message.reply_text("⏳ Preparing Flowchart PDF...")
    await execute_flowchart(update.effective_chat.id, context, status_msg)


async def button_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    session = get_user_session(context)

    if query.data == "toggle_summary":
        session["include_summary"] = not session["include_summary"]
        await query.edit_message_reply_markup(
            reply_markup=get_action_keyboard(
                session["include_summary"],
                has_fake_list=bool(session.get("fake_list")),
                sup_top_n=session.get("sup_top_n", 5),
            )
        )

    elif query.data in ("set_top_3", "set_top_5", "set_top_7"):
        new_top_n = int(query.data.split("_")[-1])
        session["sup_top_n"] = new_top_n
        await query.edit_message_reply_markup(
            reply_markup=get_action_keyboard(
                session["include_summary"],
                has_fake_list=bool(session.get("fake_list")),
                sup_top_n=new_top_n,
            )
        )

    elif query.data == "clear_fake_list":
        session["fake_list"] = []
        await query.edit_message_reply_markup(
            reply_markup=get_action_keyboard(
                session["include_summary"],
                has_fake_list=False,
                sup_top_n=session.get("sup_top_n", 5),
            )
        )
        await query.answer("⚪ Buffer list cleared.", show_alert=False)

    elif query.data == "clear_queue":
        cleanup_user_session(context)
        await query.edit_message_text("🗑️ All queued files cleared. Send new Excel or ZIP files anytime.")

    elif query.data == "merge_now":
        await execute_merge(query.message.chat_id, context, query.message)

    elif query.data == "export_flowchart":
        await execute_flowchart(query.message.chat_id, context, query.message)


async def post_init(app: Application):
    commands = [
        BotCommand("start", "Show Instructions"),
        BotCommand("merge", "• Merge excel files"),
        BotCommand("flowchart", "• Generate Flowchart PDF"),
        BotCommand("list", "• View queued files"),
        BotCommand("clear", "• Clear all queued files"),
    ]
    await app.bot.set_my_commands(commands)
    await app.bot.set_chat_menu_button(menu_button=MenuButtonCommands())


def main():
    app = (
        Application.builder()
        .token(BOT_TOKEN)
        .connect_timeout(30)
        .read_timeout(60)
        .write_timeout(120)
        .pool_timeout(30)
        .post_init(post_init)
        .build()
    )

    app.add_handler(CommandHandler("start", start_command))
    app.add_handler(CommandHandler("help", start_command))
    app.add_handler(CommandHandler("list", list_command))
    app.add_handler(CommandHandler("clear", clear_command))
    app.add_handler(CommandHandler("merge", merge_command))
    app.add_handler(CommandHandler("flowchart", flowchart_command))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(CallbackQueryHandler(button_callback))

    print("Bot is running...")
    app.run_polling()


if __name__ == "__main__":
    main()
