# NOTICE: REDACTED PORTFOLIO COPY
# Sensitive organizational values have been replaced with "****".
# Function structure and processing order are retained; this copy is not runnable.
# Publication requires an independent confidentiality review.

from pathlib import Path
from datetime import date, datetime
from collections import Counter
import argparse
import re
import time

import pandas as pd
import requests
import urllib3
from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Sheet names
SHEET_DASHBOARD = "01_Dashboard"
SHEET_CHANGE_LOG = "02_Change Log"
SHEET_CL30N = "03_CL30N_Master"
SHEET_STOCK = "04_Stock_MD07"
SHEET_PO = "05_ZQME001_Purchase_Orders"
SHEET_ALLOCATION = "06_PO_Allocation_Check"
SHEET_COOIS_LINK = "07_COOIS_Planned_Order_Link"
SHEET_PKT_CHECK = "08_PKT_CL30N_Check"
SHEET_WORKFLOW_AWF = "09_Workflow_AWF"
SHEET_OPEN_ORDERS_NEW_DESIGN = "10_Open_Orders_New_Design"
SHEET_NOT_LOADED_PKT = "11_Neincarcate_in_PKT"
SHEET_RECEIVED_HOUSINGS = "12_Carcase_receptionate"
SHEET_PMK_PMV_ORDERS = "13_Comenzi_****_****"

MAIN_VENDORS = {"****", "**** (****)"}
DESTINATION_PLANTS = ["****", "****", "****"]
DESTINATION_PLANT_SET = set(DESTINATION_PLANTS)

# -----------------------------------------------------------------------------
# Helpers
# -----------------------------------------------------------------------------

def clean_text(value):
    return str(value).strip()


def quantity_to_number(value):
    text = clean_text(value).replace(",", ".")
    if text.lower() in {"", "no sap", "no location", "nan"}:
        return 0
    try:
        return int(float(text))
    except Exception:
        return 0


def connector_type(description):
    description = clean_text(description).upper()
    if description.startswith("****"):
        return "****"
    if description.startswith("****"):
        return "****"
    if description.startswith("****"):
        return "****"
    if description.startswith("****"):
        return "****"
    return "Other"


def dpr_reserve_quantity(connector_type_value):
    if connector_type_value == "****":
        return 3
    if connector_type_value == "****":
        return 5
    return 0


def join_unique(values):
    result = []
    for value in values:
        value = clean_text(value)
        if value and value not in result:
            result.append(value)
    return " / ".join(result) if result else ""


def parse_date(value):
    text = clean_text(value)
    for date_format in ("%d.%m.%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, date_format).date()
        except Exception:
            pass
    return None


def ensure_columns(df, columns):
    df = df.copy().fillna("")
    for column in columns:
        if column not in df.columns:
            df[column] = ""
    return df

# -----------------------------------------------------------------------------
# Workbook creation
# -----------------------------------------------------------------------------

def source_search_roots(script_folder):
    """Current transformed inputs are stored beside centralization.py."""
    source_folder = Path(script_folder).resolve()
    return [source_folder] if source_folder.exists() else []


def normalize_header(value):
    """Normalize spacing in an Excel column header."""
    return re.sub(r"\s+", " ", clean_text(value)).strip()


def source_validation_rule(file_name):
    """Return required headers for a known transformed source file."""
    name = file_name.lower()

    rules = [
        ("comenzi pmk pmv", [
            "Workflow ID",
            "Connector SAP",
            "Data",
        ]),
        ("neincarcate in pkt", [
            "PKT Component",
            "Connector Quantity",
            "PKT Reloc. Plant",
            "Connector SAP",
            "Connector Ordering Date",
        ]),
        ("carcase receptionate", [
            "Connector SAP",
            "Connector Description",
            "Connector Quantity",
            "SAP Factura",
            "Received Date",
            "Comments",
            "Part missing?",
        ]),
        ("coois pa bpa ma ka", [
            "PA/BPA/MA/KA SAP",
            "Planned Order No.",
            "PA/BPA/MA/KA Description",
            "PA/BPA/MA/KA Req. Quantity",
        ]),
        ("coois connector", [
            "Planned Order No.",
            "Connector SAP",
            "PA Requirement Date",
            "Connector Description",
        ]),
        ("open orders with new design", [
            "Date",
            "Client Company",
            "Client person name",
            "SAP MA KA No.",
            "MA KA Description",
            "Mapa incompleta",
            "Other Departments' Remarks",
            "Connector SAP",
            "Connector Status",
        ]),
        ("workflow zita style", ["PLM Status", "Workflow"]),
        ("raport awf jovic", [
            "ID",
            "Name",
            "SAP-Nr. ****",
            "SAP-Nr. ****",
            "SAP-Nr. ****",
            "SAP-nr. ****",
            "Workflow_created_start",
            "Sample_Parts_received",
        ]),
        ("zqme001", [
            "Connector SAP",
            "Connector Description",
            "PO Date",
            "Purch.Req.",
            "PO No.",
            "Sales Doc.",
            "Vendor",
            "FOR Plant",
            "Requester",
            "Connector Quantity",
        ]),
        ("cl30n", [
            "Connector SAP",
            "Connector Description",
            "Components",
            "No. of Components",
            "Wires/Others",
        ]),
        ("lx03", [
            "**** location",
            "Connector SAP",
            "Connector Description",
        ]),
    ]

    for marker, required_columns in rules:
        if marker in name:
            return required_columns, None

    if "pkt" in name:
        return None, {
            "PKT ID": ["PKT ID", "ID"],
            "PKT Status": ["PKT Status", "Status Description", "Status"],
            "PKT Component": ["PKT Component", "Article Number", "Component"],
            "PKT Request Date": ["PKT Request Date", "Request Date"],
            "PKT Status Date": ["PKT Status Date", "Status Date"],
            "PKT Reloc. Plant": ["PKT Reloc. Plant", "Relocation Plant"],
            "PKT Purpose": ["PKT Purpose", "Purpose"],
        }

    if "stock" in name and "md07" in name:
        return [
            "Connector SAP",
            "Connector Description",
            "**** stock (****)",
            "**** location",
        ], None

    return None, None


def validate_excel_source(file_path, sheet_name=0, retries=6, delay=1.0):
    """
    Validate only the header row.

    OneDrive can temporarily expose an incomplete XLSX while another process is
    replacing it. Retry transient ZIP/permission failures before rejecting it.
    """
    file_path = Path(file_path)
    required_columns, required_aliases = source_validation_rule(file_path.name)

    header_df = None
    last_error = None
    previous_size = None

    for attempt in range(1, retries + 1):
        try:
            current_size = file_path.stat().st_size
            if current_size <= 0:
                raise ValueError("Workbook is empty")

            # On retries, allow OneDrive time to finish replacing the file.
            if previous_size is not None and current_size != previous_size:
                time.sleep(delay)
            previous_size = current_size

            header_df = pd.read_excel(
                file_path,
                sheet_name=sheet_name,
                nrows=0,
                engine="openpyxl",
            )
            break
        except Exception as error:
            # Includes zipfile.BadZipFile raised when OneDrive temporarily
            # exposes an incomplete XLSX during file replacement.
            last_error = error
            if attempt < retries:
                print(
                    f"  Waiting for workbook to become ready "
                    f"({attempt}/{retries}): {file_path.name}"
                )
                time.sleep(delay)

    if header_df is None:
        return False, f"Could not read workbook header after {retries} attempts: {last_error}", []

    headers = [normalize_header(column) for column in header_df.columns]
    header_set = set(headers)

    if headers:
        unnamed_count = sum(
            header.lower().startswith("unnamed:")
            for header in headers
        )
        if headers[0].count(";") >= 5 or (
            len(headers) > 5
            and unnamed_count >= len(headers) - 2
        ):
            return (
                False,
                "Suspicious header structure; this may be a delimited export "
                "or the wrong workbook type.",
                headers,
            )

    missing = []
    for column in required_columns or []:
        if normalize_header(column) not in header_set:
            missing.append(column)

    for logical_name, aliases in (required_aliases or {}).items():
        normalized_aliases = {normalize_header(alias) for alias in aliases}
        if not header_set.intersection(normalized_aliases):
            missing.append(f"{logical_name} ({' / '.join(aliases)})")

    if missing:
        return False, f"Missing required column(s): {missing}", headers

    return True, "", headers

def find_source_file(script_folder, patterns):
    """Find a validated source only in the folder containing this script."""
    source_folder = Path(script_folder).resolve()
    matches = []

    for pattern in patterns:
        matches.extend(source_folder.glob(pattern))

    clean_matches = []
    seen = set()

    for match in matches:
        if not match.is_file():
            continue

        resolved = match.resolve()
        if resolved in seen:
            continue
        seen.add(resolved)

        name = match.name.lower()
        if name.startswith("~$"):
            continue
        if name.startswith("central"):
            continue
        if "connector_centralized" in name:
            continue

        clean_matches.append(match)

    if not clean_matches:
        print(f"No matching source found in: {source_folder}")
        print(f"Patterns checked: {patterns}")
        return None

    def priority(path):
        name = path.name.lower()
        if "final" in name:
            file_priority = 0
        elif "updated" in name:
            file_priority = 1
        else:
            file_priority = 2

        return (
            file_priority,
            -path.stat().st_mtime,
            len(name),
            name,
        )

    valid_candidates = []
    print(f"\nSource folder: {source_folder}")

    for candidate in sorted(clean_matches, key=priority):
        valid, reason, headers = validate_excel_source(candidate)

        if valid:
            valid_candidates.append(candidate)
            print(f"  VALID: {candidate.name}")
        else:
            print(f"  REJECTED: {candidate.name}")
            print(f"    Reason: {reason}")
            if headers:
                print(f"    Headers: {headers}")

    if not valid_candidates:
        print("No matching source passed validation.")
        return None

    selected = sorted(valid_candidates, key=priority)[0]
    print(f"  SELECTED: {selected}")

    if len(valid_candidates) > 1:
        alternatives = [
            candidate.name
            for candidate in valid_candidates
            if candidate != selected
        ]
        print(f"  Other valid candidate(s): {alternatives}")

    return selected

def read_first_sheet(source_path, fallback_columns):
    if source_path is None:
        return pd.DataFrame(columns=fallback_columns)
    try:
        df = pd.read_excel(source_path, sheet_name=0, dtype=str, engine="openpyxl").fillna("")
    except Exception:
        df = pd.DataFrame(columns=fallback_columns)
    return ensure_columns(df, fallback_columns)



def find_all_valid_source_files(script_folder, patterns):
    """Return every unique validated matching source, final files before updated files."""
    source_folder = Path(script_folder).resolve()
    matches = []
    seen = set()

    for pattern in patterns:
        for match in source_folder.glob(pattern):
            if not match.is_file():
                continue
            resolved = match.resolve()
            if resolved in seen:
                continue
            seen.add(resolved)
            name = match.name.lower()
            if name.startswith("~$") or name.startswith("central"):
                continue
            matches.append(match)

    def priority(path):
        name = path.name.lower()
        file_priority = 0 if "final" in name else 1 if "updated" in name else 2
        return (file_priority, name)

    valid = []
    print(f"\nSource folder: {source_folder}")

    for candidate in sorted(matches, key=priority):
        validation_result = validate_excel_source(candidate)
        is_valid = validation_result[0]
        reason = validation_result[1]
        headers = validation_result[2] if len(validation_result) > 2 else []

        if is_valid:
            print(f"  VALID: {candidate.name}")
            valid.append(candidate)
        else:
            print(f"  REJECTED: {candidate.name}")
            print(f"    Reason: {reason}")
            if headers:
                print(f"    Headers: {headers}")

    if not valid:
        print("No matching source passed validation.")

    return valid


def read_all_md07_sources(script_folder):
    """Combine all country MD07 final files into one stock table."""
    patterns = [
        "MD07*final*.xlsx",
        "*Stock*MD07*final*.xlsx",
        "*MD07*LX03*final*.xlsx",
    ]
    candidates = find_all_valid_source_files(script_folder, patterns)

    # Never combine an updated file with its final equivalent.
    # The final-file patterns above intentionally select country final outputs only.
    stock_columns = [
        "Mexico stock (****)",
        "China stock (****)",
        "Tunisia stock (****)",
        "**** stock (****)",
    ]
    frames = []
    used_sources = []

    for source in candidates:
        df = pd.read_excel(source, sheet_name=0, dtype=str, engine="openpyxl").fillna("")
        df.columns = [normalize_header(column) for column in df.columns]
        if "Connector SAP" not in df.columns or "Connector Description" not in df.columns:
            print(f"  REJECTED MD07 merge: {source.name} - missing connector columns")
            continue

        present_stock_columns = [column for column in stock_columns if column in df.columns]
        if not present_stock_columns:
            print(f"  REJECTED MD07 merge: {source.name} - missing country stock column")
            continue

        keep = ["Connector SAP", "Connector Description"] + present_stock_columns
        frames.append(df[keep].copy())
        used_sources.append(source)
        print(f"  INCLUDED MD07: {source.name} ({len(df)} rows)")

    if not frames:
        return pd.DataFrame(columns=["Connector SAP", "Connector Description"] + stock_columns), []

    combined = pd.concat(frames, ignore_index=True, sort=False).fillna("")
    combined["Connector SAP"] = combined["Connector SAP"].map(normalize_connector_sap_key)
    combined["Connector Description"] = combined["Connector Description"].map(clean_text)

    for column in stock_columns:
        if column not in combined.columns:
            combined[column] = ""
        combined[column] = combined[column].map(clean_text)

    # Preserve duplicate source rows when their description differs, while combining
    # the four country quantities for identical SAP/description pairs.
    combined = combined.groupby(
        ["Connector SAP", "Connector Description"],
        sort=False,
        as_index=False,
    ).agg({column: join_unique for column in stock_columns})

    print(f"Combined MD07 sources: {len(used_sources)} files, {len(combined)} rows")
    return combined, used_sources



def normalize_connector_sap_key(value):
    text = clean_text(value)
    if text.endswith(".0"):
        text = text[:-2]
    return text


def build_stock_md07_with_lx03(stock_df, lx03_df=None):
    """Add/refresh **** location in 04_Stock_MD07 using LX03 by Connector SAP."""
    stock_columns = ["Connector SAP", "Connector Description", "**** stock (****)", "**** location"]
    lx03_columns = ["**** location", "Connector SAP", "Connector Description"]

    stock_df = ensure_columns(stock_df, stock_columns)
    for column in stock_df.columns:
        stock_df[column] = stock_df[column].map(clean_text)

    stock_df["__connector_sap_key"] = stock_df["Connector SAP"].map(normalize_connector_sap_key)

    if lx03_df is not None and not lx03_df.empty:
        lx03_df = ensure_columns(lx03_df, lx03_columns)
        for column in lx03_df.columns:
            lx03_df[column] = lx03_df[column].map(clean_text)

        lx03_df["__connector_sap_key"] = lx03_df["Connector SAP"].map(normalize_connector_sap_key)
        lx03_lookup = (
            lx03_df[lx03_df["**** location"].map(clean_text) != ""]
            .drop_duplicates("__connector_sap_key")
            [["__connector_sap_key", "**** location"]]
            .rename(columns={"**** location": "__lx03_****_location"})
        )

        stock_df = stock_df.merge(lx03_lookup, on="__connector_sap_key", how="left")
        stock_df["**** location"] = stock_df["__lx03_****_location"].replace("", pd.NA).combine_first(
            stock_df["**** location"].replace("", pd.NA)
        ).fillna("No location")
        stock_df = stock_df.drop(columns=["__lx03_****_location"])
    else:
        stock_df["**** location"] = stock_df["**** location"].replace("", pd.NA).fillna("No location")

    stock_df = stock_df.drop(columns=["__connector_sap_key"])
    return stock_df[stock_columns]


def find_lx03_source(script_folder):
    return find_source_file(script_folder, [
        "LX03*final*.xlsx",
        "LX03*updated*.xlsx",
        "LX03*.xlsx",
        "*LX03*final*.xlsx",
        "*LX03*updated*.xlsx",
        "*LX03*.xlsx",
    ])


def write_dataframe_to_workbook_sheet(workbook_path, sheet_name, df, insert_position=None, widths=None):
    # rich_text=True is essential: Sheet 08 contains CellRichText values.
    # Loading without it converts rich text to plain strings on the next save.
    wb = load_workbook(workbook_path, rich_text=True)
    if sheet_name in wb.sheetnames:
        old_position = wb.sheetnames.index(sheet_name)
        del wb[sheet_name]
        if insert_position is None:
            insert_position = old_position
    elif insert_position is None:
        insert_position = len(wb.sheetnames)

    ws = wb.create_sheet(sheet_name, insert_position)
    headers = list(df.columns)
    ws.append(headers)
    for _, row in df.iterrows():
        ws.append([row[column] for column in headers])

    thin_gray = Side(style="thin", color="D9D9D9")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center")
        cell.border = Border(bottom=thin_gray)

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = Border(bottom=thin_gray)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    if widths:
        for column_letter, width in widths.items():
            ws.column_dimensions[column_letter].width = width
    else:
        for column_cells in ws.columns:
            column_letter = get_column_letter(column_cells[0].column)
            max_len = max(len(str(cell.value).split("\n")[0]) if cell.value is not None else 0 for cell in column_cells)
            ws.column_dimensions[column_letter].width = min(max(max_len + 2, 10), 45)

    wb.save(workbook_path)


def write_stock_md07_locations_sheet(workbook_path):
    """Refresh 04_Stock_MD07 so **** location is pulled from LX03 by Connector SAP."""
    script_folder = Path(__file__).resolve().parent
    lx03_source = find_lx03_source(script_folder)

    stock_df = pd.read_excel(workbook_path, sheet_name=SHEET_STOCK, dtype=str, engine="openpyxl").fillna("")
    lx03_df = read_first_sheet(lx03_source, ["**** location", "Connector SAP", "Connector Description"])
    refreshed_stock_df = build_stock_md07_with_lx03(stock_df, lx03_df)

    write_dataframe_to_workbook_sheet(
        workbook_path,
        SHEET_STOCK,
        refreshed_stock_df,
        widths={"A": 16, "B": 42, "C": 18, "D": 22},
    )

    return len(refreshed_stock_df), lx03_source


def dashboard_df():
    return pd.DataFrame([
        {
            "Area": "Workbook",
            "Metric": "Centralized workbook created",
            "Count": "",
            "Critical Count": "",
            "Last Run Date": str(date.today()),
            "Open Issues": "",
            "Notes": "Initial workbook created by centralization.py. Additional rules can be added later.",
        }
    ])


def change_log_df():
    return pd.DataFrame(columns=[
        "Run Date",
        "Source File",
        "Change Type",
        "Severity",
        "Primary Key",
        "Field Changed",
        "Old Value",
        "New Value",
        "Comment",
    ])


def style_sheet(ws):
    thin_gray = Side(style="thin", color="D9D9D9")
    if ws.max_row >= 1:
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center")
            cell.border = Border(bottom=thin_gray)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = Border(bottom=thin_gray)
    ws.freeze_panes = "A2"
    if ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = ws.dimensions
    for column_cells in ws.columns:
        letter = get_column_letter(column_cells[0].column)
        max_len = max(len(str(cell.value).split("\n")[0]) if cell.value is not None else 0 for cell in column_cells)
        ws.column_dimensions[letter].width = min(max(max_len + 2, 10), 45)


def create_centralized_workbook(workbook_path):
    script_folder = Path(__file__).resolve().parent

    cl30n_columns = ["Connector SAP", "Connector Description", "Components", "No. of Components", "Wires/Others"]
    stock_columns = ["Connector SAP", "Connector Description", "**** stock (****)", "**** location"]
    po_columns = [
        "Connector SAP",
        "Connector Description",
        "PO Date",
        "Purch.Req.",
        "PO No.",
        "Sales Doc.",
        "Vendor",
        "FOR Plant",
        "Requester",
        "Connector Quantity",
    ]

    cl30n_source = find_source_file(script_folder, ["CL30N*final*.xlsx", "CL30N*updated*.xlsx", "CL30N*.xlsx"])
    stock_df, stock_sources = read_all_md07_sources(script_folder)
    po_source = find_source_file(script_folder, ["ZQME001*final*.xlsx", "ZQME001*updated*.xlsx", "ZQME001*.xlsx"])
    lx03_source = find_lx03_source(script_folder)

    lx03_df = read_first_sheet(lx03_source, ["**** location", "Connector SAP", "Connector Description"])
    stock_df = build_stock_md07_with_lx03(stock_df, lx03_df)

    sheet_data = {
        SHEET_DASHBOARD: dashboard_df(),
        SHEET_CHANGE_LOG: change_log_df(),
        SHEET_CL30N: read_first_sheet(cl30n_source, cl30n_columns),
        SHEET_STOCK: stock_df,
        SHEET_PO: read_first_sheet(po_source, po_columns),
    }

    workbook_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(workbook_path, engine="openpyxl") as writer:
        for sheet_name, df in sheet_data.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)

    wb = load_workbook(workbook_path)
    for ws in wb.worksheets:
        style_sheet(ws)
    wb.save(workbook_path)

    return {
        SHEET_CL30N: str(cl30n_source) if cl30n_source else "created empty",
        SHEET_STOCK: (
            " | ".join(str(source) for source in stock_sources)
            if stock_sources
            else "created empty"
        ),
        "LX03_****_location": str(lx03_source) if lx03_source else "created empty",
        SHEET_PO: str(po_source) if po_source else "created empty",
    }

# -----------------------------------------------------------------------------
# 06_PO_Allocation_Check
# -----------------------------------------------------------------------------

def fixed_slot_text(values_by_plant, slot_width=11):
    return " | ".join(str(values_by_plant.get(plant, "") or "").ljust(slot_width) for plant in DESTINATION_PLANTS).rstrip()


def dpr_po_sales_doc_block(dpr_rows):
    po_by_plant = {}
    sales_by_plant = {}
    for plant in DESTINATION_PLANTS:
        plant_rows = dpr_rows[dpr_rows["FOR Plant"] == plant]
        po_by_plant[plant] = join_unique(plant_rows["PO No."])
        sales_by_plant[plant] = join_unique(plant_rows["Sales Doc."])
    return "\n".join([
        fixed_slot_text({"****": "****", "****": "****", "****": "****"}),
        fixed_slot_text(po_by_plant),
        fixed_slot_text(sales_by_plant),
    ])


def customer_order_messages(dpr_rows, run_date):
    messages = []
    for _, row in dpr_rows.iterrows():
        po_number = clean_text(row.get("PO No.", ""))
        sales_doc = clean_text(row.get("Sales Doc.", ""))
        if not po_number or sales_doc:
            continue
        plant = clean_text(row.get("FOR Plant", ""))
        po_date = parse_date(row.get("PO Date", ""))
        if po_date is None:
            message = f"Customer Order not present for {plant} PO {po_number}"
        else:
            age_days = (run_date - po_date).days
            if age_days < 2:
                message = f"Customer Order not present for {plant} PO {po_number}; wait 1-2 days"
            else:
                message = f"No customer number present for {plant} PO {po_number}"
        if message not in messages:
            messages.append(message)
    return messages


def build_po_allocation(po_df, stock_df, run_date=None):
    if run_date is None:
        run_date = date.today()

    required_po = ["Connector SAP", "Connector Description", "PO Date", "Purch.Req.", "PO No.", "Sales Doc.", "Vendor", "FOR Plant", "Requester", "Connector Quantity"]
    required_stock = ["Connector SAP", "**** stock (****)", "**** location"]
    po_df = ensure_columns(po_df, required_po)
    stock_df = ensure_columns(stock_df, required_stock)

    for column in required_po:
        po_df[column] = po_df[column].map(clean_text)
    stock_df["Connector SAP"] = stock_df["Connector SAP"].map(clean_text)

    po_df["Connector Quantity Num"] = po_df["Connector Quantity"].map(quantity_to_number)
    po_df["Connector Type"] = po_df["Connector Description"].map(connector_type)

    stock_lookup = stock_df.drop_duplicates("Connector SAP").set_index("Connector SAP").to_dict("index") if not stock_df.empty else {}
    keys = po_df[po_df["Connector Type"].isin(["****", "****"])][["Connector SAP", "Connector Description", "Connector Type"]].drop_duplicates()

    rows = []
    for _, key in keys.iterrows():
        sap = key["Connector SAP"]
        desc = key["Connector Description"]
        typ = key["Connector Type"]
        group = po_df[(po_df["Connector SAP"] == sap) & (po_df["Connector Description"] == desc)]
        main = group[group["Vendor"].isin(MAIN_VENDORS)]
        dpr = group[(group["Vendor"] == "**** (****)") & (group["FOR Plant"].isin(DESTINATION_PLANT_SET))]

        lisa_qty = int(main[main["Vendor"] == "**** (****)"]["Connector Quantity Num"].sum())
        dis_qty = int(main[main["Vendor"] == "****"]["Connector Quantity Num"].sum())
        source_qty = lisa_qty + dis_qty
        dpr_qty = int(dpr["Connector Quantity Num"].sum())
        to_6711 = int(dpr[dpr["FOR Plant"] == "****"]["Connector Quantity Num"].sum())
        to_5237 = int(dpr[dpr["FOR Plant"] == "****"]["Connector Quantity Num"].sum())
        to_6114 = int(dpr[dpr["FOR Plant"] == "****"]["Connector Quantity Num"].sum())

        reserve = dpr_reserve_quantity(typ)
        stock_row = stock_lookup.get(sap, {})
        dpr_stock = quantity_to_number(stock_row.get("**** stock (****)", "0"))
        location = clean_text(stock_row.get("**** location", "No location")) or "No location"
        if location.lower() in {"", "nan"}:
            location = "No location"
        no_stock_location = dpr_stock <= 0 and location.lower() == "no location"
        difference = source_qty - dpr_qty

        missing_plants = []
        if to_6711 == 0:
            missing_plants.append("****")
        if to_5237 == 0:
            missing_plants.append("****")
        if to_6114 == 0:
            missing_plants.append("****")

        status_parts = []
        if source_qty == 0 and dpr_qty > 0:
            status_parts.append("Missing source PO")
        elif dpr_qty > source_qty:
            status_parts.append(f"Shortage - outgoing exceeds source by {dpr_qty - source_qty} pcs")
        elif dpr_qty == source_qty and dpr_qty > 0:
            status_parts.append("Not for ****")
        elif dpr_qty == 0:
            status_parts.append("Trigger order for missing plant PO: " + ", ".join(missing_plants))
            if no_stock_location:
                status_parts.append(f"{reserve} for DPR")
        else:
            status_parts.append(f"{reserve} for DPR")
            if missing_plants:
                status_parts.append("Trigger order for missing plant PO: " + ", ".join(missing_plants))

        status_parts.extend(customer_order_messages(dpr, run_date))

        rows.append({
            "Connector SAP": sap,
            "Connector Description": desc,
            "Lisa Qty": lisa_qty,
            "DIS Qty": dis_qty,
            "**** Outgoing Qty": dpr_qty,
            "**** PO | Sales Doc. by Plant": dpr_po_sales_doc_block(dpr),
            "To ****": to_6711,
            "To ****": to_5237,
            "To ****": to_6114,
            "Difference": difference,
            "DPR Stock (****)": dpr_stock,
            "**** location": location,
            "Status": "; ".join(status_parts),
        })

    output_columns = [
        "Connector SAP",
        "Connector Description",
        "Lisa Qty",
        "DIS Qty",
        "**** Outgoing Qty",
        "**** PO | Sales Doc. by Plant",
        "To ****",
        "To ****",
        "To ****",
        "Difference",
        "DPR Stock (****)",
        "**** location",
        "Status",
    ]

    # Keep the expected schema even when no allocation rows are produced.
    # Without explicit columns, pandas creates an empty DataFrame with zero
    # columns and openpyxl later exposes one blank worksheet column, causing
    # headers[column - 1] to raise IndexError.
    result = pd.DataFrame(rows, columns=output_columns)
    if not result.empty:
        result["_sort"] = pd.to_numeric(result["Connector SAP"], errors="coerce")
        result = (
            result
            .sort_values(
                ["_sort", "Connector SAP", "Connector Description"],
                na_position="last",
            )
            .drop(columns=["_sort"])
            .reset_index(drop=True)
        )
    return result


def write_po_allocation_sheet(workbook_path):
    po_df = pd.read_excel(workbook_path, sheet_name=SHEET_PO, dtype=str, engine="openpyxl").fillna("")
    stock_df = pd.read_excel(workbook_path, sheet_name=SHEET_STOCK, dtype=str, engine="openpyxl").fillna("")
    allocation_df = build_po_allocation(po_df, stock_df)

    wb = load_workbook(workbook_path)
    if SHEET_ALLOCATION in wb.sheetnames:
        del wb[SHEET_ALLOCATION]
    insert_position = wb.sheetnames.index(SHEET_PO) + 1 if SHEET_PO in wb.sheetnames else len(wb.sheetnames)
    ws = wb.create_sheet(SHEET_ALLOCATION, insert_position)
    headers = list(allocation_df.columns)
    ws.append(headers)
    for _, row in allocation_df.iterrows():
        ws.append([row[column] for column in headers])

    thin_gray = Side(style="thin", color="D9D9D9")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center")
        cell.border = Border(bottom=thin_gray)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            header = headers[cell.column - 1]
            if header == "**** PO | Sales Doc. by Plant":
                cell.font = Font(name="Consolas", size=10)
                cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
            else:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = Border(bottom=thin_gray)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for row_number in range(2, ws.max_row + 1):
        ws.row_dimensions[row_number].height = 48
    # Iterate over the known headers rather than ws.columns.  An empty sheet
    # can still report one blank worksheet column, which is not a real header.
    for column_number, header in enumerate(headers, start=1):
        letter = get_column_letter(column_number)
        column_cells = [
            ws.cell(row=row_number, column=column_number)
            for row_number in range(1, ws.max_row + 1)
        ]
        if header == "**** PO | Sales Doc. by Plant":
            ws.column_dimensions[letter].width = 46
        elif header == "Status":
            ws.column_dimensions[letter].width = 60
        elif header == "Connector Description":
            ws.column_dimensions[letter].width = 36
        else:
            max_len = max(
                (
                    len(str(cell.value).split("\n")[0])
                    if cell.value is not None
                    else 0
                )
                for cell in column_cells
            )
            ws.column_dimensions[letter].width = min(max(max_len + 2, 10), 28)
    wb.save(workbook_path)
    return len(allocation_df)


# -----------------------------------------------------------------------------
# 07_COOIS_Planned_Order_Link
# -----------------------------------------------------------------------------

def normalize_join_key(value):
    text = clean_text(value)
    if text.endswith(".0"):
        text = text[:-2]
    return text


def numeric_sort_key(value):
    text = normalize_join_key(value)
    try:
        return int(float(text))
    except Exception:
        return 10**18


def build_coois_planned_order_link(connector_df, pa_df, stock_df):
    connector_columns = [
        "Planned Order No.",
        "Connector SAP",
        "PA Requirement Date",
        "Connector Description",
    ]
    pa_columns = [
        "PA/BPA/MA/KA SAP",
        "Planned Order No.",
        "PA/BPA/MA/KA Description",
        "PA/BPA/MA/KA Req. Quantity",
    ]
    stock_columns = [
        "Connector SAP",
        "**** stock (****)",
        "**** location",
    ]

    connector_df = ensure_columns(connector_df, connector_columns)
    pa_df = ensure_columns(pa_df, pa_columns)
    stock_df = ensure_columns(stock_df, stock_columns)

    for df in [connector_df, pa_df, stock_df]:
        for column in df.columns:
            df[column] = df[column].map(clean_text)

    connector_df["__planned_order_key"] = connector_df["Planned Order No."].map(normalize_join_key)
    connector_df["__connector_sap_key"] = connector_df["Connector SAP"].map(normalize_join_key)
    connector_df["__connector_sap_sort"] = connector_df["Connector SAP"].map(numeric_sort_key)

    pa_df["__planned_order_key"] = pa_df["Planned Order No."].map(normalize_join_key)
    stock_df["__connector_sap_key"] = stock_df["Connector SAP"].map(normalize_join_key)

    stock_lookup = stock_df.drop_duplicates("__connector_sap_key")[[
        "__connector_sap_key",
        "**** stock (****)",
        "**** location",
    ]]

    merged = connector_df.merge(
        pa_df[[
            "__planned_order_key",
            "PA/BPA/MA/KA SAP",
            "PA/BPA/MA/KA Description",
            "PA/BPA/MA/KA Req. Quantity",
        ]],
        on="__planned_order_key",
        how="left",
    ).merge(
        stock_lookup,
        on="__connector_sap_key",
        how="left",
    )

    merged["**** stock (****)"] = merged["**** stock (****)"].replace("", pd.NA).fillna("0")
    merged["**** location"] = merged["**** location"].replace("", pd.NA).replace("nan", pd.NA).fillna("No location")

    output_columns = [
        "Connector SAP",
        "Connector Description",
        "PA Requirement Date",
        "Planned Order No.",
        "PA/BPA/MA/KA SAP",
        "PA/BPA/MA/KA Description",
        "PA/BPA/MA/KA Req. Quantity",
        "**** stock (****)",
        "**** location",
    ]

    result = merged.sort_values(
        by=["__connector_sap_sort", "Connector SAP", "Planned Order No."],
        ascending=[True, True, True],
        na_position="last",
    ).reset_index(drop=True)

    return result[output_columns]


def write_coois_planned_order_link_sheet(workbook_path):
    script_folder = Path(__file__).resolve().parent

    connector_source = find_source_file(script_folder, [
        "COOIS Connector*final*.xlsx",
        "COOIS Connector*updated*.xlsx",
        "COOIS Connector*.xlsx",
    ])
    pa_source = find_source_file(script_folder, [
        "COOIS PA BPA MA KA*final*.xlsx",
        "COOIS PA BPA MA KA*updated*.xlsx",
        "COOIS PA BPA MA KA*.xlsx",
    ])

    connector_columns = [
        "Planned Order No.",
        "Connector SAP",
        "PA Requirement Date",
        "PA Requirement Quantity",
        "Connector Description",
    ]
    pa_columns = [
        "PA/BPA/MA/KA SAP",
        "Planned Order No.",
        "PA/BPA/MA/KA Description",
        "PA/BPA/MA/KA Req. Quantity",
    ]

    connector_df = read_first_sheet(connector_source, connector_columns)
    pa_df = read_first_sheet(pa_source, pa_columns)
    stock_df = pd.read_excel(workbook_path, sheet_name=SHEET_STOCK, dtype=str, engine="openpyxl").fillna("")

    link_df = build_coois_planned_order_link(connector_df, pa_df, stock_df)

    wb = load_workbook(workbook_path)
    if SHEET_COOIS_LINK in wb.sheetnames:
        del wb[SHEET_COOIS_LINK]

    if SHEET_ALLOCATION in wb.sheetnames:
        insert_position = wb.sheetnames.index(SHEET_ALLOCATION) + 1
    elif SHEET_PO in wb.sheetnames:
        insert_position = wb.sheetnames.index(SHEET_PO) + 1
    else:
        insert_position = len(wb.sheetnames)

    ws = wb.create_sheet(SHEET_COOIS_LINK, insert_position)
    headers = list(link_df.columns)
    ws.append(headers)
    for _, row in link_df.iterrows():
        ws.append([row[column] for column in headers])

    thin_gray = Side(style="thin", color="D9D9D9")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center")
        cell.border = Border(bottom=thin_gray)

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = Border(bottom=thin_gray)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    column_widths = {
        "A": 16,
        "B": 42,
        "C": 20,
        "D": 18,
        "E": 20,
        "F": 52,
        "G": 26,
        "H": 18,
        "I": 18,
    }
    for column_letter, width in column_widths.items():
        ws.column_dimensions[column_letter].width = width

    wb.save(workbook_path)
    return len(link_df)

# -----------------------------------------------------------------------------
# 08_PKT_CL30N_Check - sheet creation
# -----------------------------------------------------------------------------

PKT_STATUS_COLORS = {
    "finished": "008000",
    "approved": "008000",
    "created": "000000",
    "rejected": "DC143C",
    "reorder": "0000FF",
    "canceled": "000000",
    "cancelled": "000000",
}
PKT_BOLD_STATUSES = {"finished", "rejected", "reorder", "canceled", "cancelled"}
PKT_OK_STATUSES = {"finished", "approved"}


def find_pkt_source(script_folder):
    return find_source_file(script_folder, [
        "PKT_final.xlsx",
        "PKT*final*.xlsx",
        "PKT_updated.xlsx",
        "PKT*updated*.xlsx",
    ])


def normalize_component(value):
    value = clean_text(value).upper()
    value = re.sub(r"^\d+\s*[Xx]\s*", "", value)
    return value.strip()


def extract_pkt_connector_saps(value):
    result = []
    for number in re.findall(r"\b\d{9}\b", clean_text(value)):
        if number not in result:
            result.append(number)
    return result


def pkt_status_font(status):
    status = clean_text(status).lower()
    return InlineFont(
        rFont="Calibri",
        sz=11,
        color=PKT_STATUS_COLORS.get(status, "000000"),
        b=status in PKT_BOLD_STATUSES,
    )


def parse_pkt_id(value):
    match = re.search(r"\d+", clean_text(value))
    return int(match.group()) if match else -1


def format_pkt_date(value):
    parsed = pd.to_datetime(clean_text(value), errors="coerce", dayfirst=True)
    if pd.isna(parsed):
        return clean_text(value)
    return parsed.strftime("%d.%m.%Y")


def elapsed_days_from_request(value, run_date=None):
    run_date = run_date or date.today()
    parsed = pd.to_datetime(clean_text(value), errors="coerce", dayfirst=True)
    if pd.isna(parsed):
        return ""
    return str(max((run_date - parsed.date()).days, 0))


def build_rich_join(parts, statuses, separator=" / "):
    rich = CellRichText()
    for index, part in enumerate(parts):
        if index:
            rich.append(TextBlock(InlineFont(rFont="Calibri", sz=11), separator))
        status = statuses[index] if index < len(statuses) else ""
        rich.append(TextBlock(pkt_status_font(status), clean_text(part)))
    return rich


def read_cl30n_component_map(workbook_path):
    cl30n_df = pd.read_excel(
        workbook_path,
        sheet_name=SHEET_CL30N,
        dtype=str,
        engine="openpyxl",
    ).fillna("")
    cl30n_df = ensure_columns(cl30n_df, ["Connector SAP", "Components"])

    result = {}
    for _, row in cl30n_df.iterrows():
        sap = normalize_connector_sap_key(row["Connector SAP"])
        if not sap:
            continue
        result.setdefault(sap, [])
        for raw_component in re.split(r"[\n/]+", clean_text(row["Components"])):
            component = normalize_component(raw_component)
            if component and component not in result[sap]:
                result[sap].append(component)
    return result


def read_pkt_events(pkt_source):
    pkt_df = pd.read_excel(pkt_source, sheet_name=0, dtype=str, engine="openpyxl").fillna("")
    aliases = {
        "PKT ID": ["PKT ID", "ID"],
        "PKT Status": ["PKT Status", "Status Description", "Status"],
        "PKT Component": ["PKT Component", "Article Number", "Component"],
        "PKT Request Date": ["PKT Request Date", "Request Date"],
        "PKT Status Date": ["PKT Status Date", "Status Date"],
        "PKT Reloc. Plant": ["PKT Reloc. Plant", "Relocation Plant"],
        "PKT Purpose": ["PKT Purpose", "Purpose"],
    }
    resolved = {
        target: next((name for name in options if name in pkt_df.columns), None)
        for target, options in aliases.items()
    }
    missing = [target for target, source in resolved.items() if source is None]
    if missing:
        raise ValueError(
            f"PKT source is missing required columns {missing}. "
            f"Available columns: {list(pkt_df.columns)}"
        )

    events = {}
    for _, row in pkt_df.iterrows():
        component = normalize_component(row[resolved["PKT Component"]])
        if not component:
            continue
        connector_saps = extract_pkt_connector_saps(row[resolved["PKT Purpose"]])
        if not connector_saps:
            continue
        event = {
            "id": parse_pkt_id(row[resolved["PKT ID"]]),
            "status": clean_text(row[resolved["PKT Status"]]).lower(),
            "component": component,
            "request_date": format_pkt_date(row[resolved["PKT Request Date"]]),
            "status_date": format_pkt_date(row[resolved["PKT Status Date"]]),
            "plant": clean_text(row[resolved["PKT Reloc. Plant"]]).upper(),
        }
        for sap in connector_saps:
            events.setdefault((sap, component), []).append(event.copy())

    for key in events:
        events[key].sort(key=lambda item: (item["id"], item["status_date"]))
    return events


def pkt_match_text(connector_sap, pkt_components, cl30n_map):
    if connector_sap not in cl30n_map:
        return "NO CL30N SAP"
    missing = sorted(set(cl30n_map[connector_sap]) - set(pkt_components))
    return "MATCH" if not missing else "Missing in PKT: " + ", ".join(missing)


def build_pkt_check_rows(pkt_events, cl30n_map):
    grouped = {}
    for (sap, component), events in pkt_events.items():
        grouped.setdefault(sap, {})[component] = events

    rows = []
    groups = []
    for sap in sorted(grouped, key=numeric_sort_key):
        components = sorted(grouped[sap])
        match_text = pkt_match_text(sap, components, cl30n_map)
        group_start = len(rows) + 2

        for component_index, component in enumerate(components):
            events = grouped[sap][component]
            request_dates = [event["request_date"] for event in events]
            elapsed_values = [elapsed_days_from_request(value) for value in request_dates]
            statuses = [event["status"] for event in events]
            reloc_entries = [
                f"{event['plant']} ({event['status']}, ID {event['id']})"
                for event in events
            ]
            highest_event = max(events, key=lambda item: item["id"])
            control = "OK" if highest_event["status"] in PKT_OK_STATUSES else "NOK"

            plants = []
            plant_statuses = []
            for event in events:
                if event["plant"] and event["plant"] not in plants:
                    plants.append(event["plant"])
                    plant_statuses.append(event["status"])

            rows.append({
                "PKT Connector SAP": sap if component_index == 0 else "",
                "PKT = CL30N": match_text if component_index == 0 else "",
                "PKT Component": component,
                "PKT Request Date": " / ".join(request_dates),
                "PKT Reloc. Plant": reloc_entries,
                "PKT Reloc. Statuses": statuses,
                "Elapsed Days": elapsed_values,
                "PKT Control": control,
                "PKT Plants": plants,
                "PKT Plant Statuses": plant_statuses,
            })

        groups.append((group_start, len(rows) + 1))
    return rows, groups


def apply_pkt_group_borders(ws, groups):
    thin = Side(style="thin", color="000000")
    no_side = Side(style=None)

    for start_row, end_row in groups:
        # The populated A and B cells remain distinct and fully boxed.
        for column in (1, 2):
            ws.cell(start_row, column).border = Border(
                left=thin if column == 1 else no_side,
                right=thin if column == 2 else no_side,
                top=thin,
                bottom=thin,
            )

        # Only the blank continuation area is merged across A:B.
        if end_row > start_row:
            ws.merge_cells(
                start_row=start_row + 1,
                start_column=1,
                end_row=end_row,
                end_column=2,
            )
            ws.cell(start_row + 1, 1).border = Border(
                left=thin, right=thin, top=thin, bottom=thin
            )

        # One outer border around the row-aligned detail area C:I.
        for row_number in range(start_row, end_row + 1):
            for column in range(3, 10):
                ws.cell(row_number, column).border = Border(
                    left=thin if column == 3 else no_side,
                    right=thin if column == 9 else no_side,
                    top=thin if row_number == start_row else no_side,
                    bottom=thin if row_number == end_row else no_side,
                )


def write_pkt_cl30n_check_sheet(workbook_path):
    script_folder = Path(__file__).resolve().parent
    pkt_source = find_pkt_source(script_folder)
    if pkt_source is None:
        print("Skipped PKT sheet creation: PKT_final.xlsx was not found")
        return 0, None

    cl30n_map = read_cl30n_component_map(workbook_path)
    rows, groups = build_pkt_check_rows(read_pkt_events(pkt_source), cl30n_map)

    wb = load_workbook(workbook_path, rich_text=True)
    if SHEET_PKT_CHECK in wb.sheetnames:
        position = wb.sheetnames.index(SHEET_PKT_CHECK)
        del wb[SHEET_PKT_CHECK]
    else:
        position = min(7, len(wb.sheetnames))
    ws = wb.create_sheet(SHEET_PKT_CHECK, position)

    headers = [
        "PKT Connector SAP", "PKT = CL30N", "PKT Component",
        "PKT Request Date", "PKT Reloc. Plant", "Elapsed Days",
        "PKT Control", "PKT Plants", "Available Stock",
    ]
    ws.append(headers)

    for item in rows:
        ws.append([
            item["PKT Connector SAP"], item["PKT = CL30N"],
            item["PKT Component"], item["PKT Request Date"],
            "", "", item["PKT Control"], "", "",
        ])
        row_number = ws.max_row
        ws.cell(row_number, 5).value = build_rich_join(
            item["PKT Reloc. Plant"], item["PKT Reloc. Statuses"]
        )
        ws.cell(row_number, 6).value = build_rich_join(
            item["Elapsed Days"], item["PKT Reloc. Statuses"]
        )
        ws.cell(row_number, 7).font = (
            Font(bold=True, color="008000")
            if item["PKT Control"] == "OK"
            else Font(bold=True, color="DC143C")
        )
        ws.cell(row_number, 8).value = build_rich_join(
            item["PKT Plants"], item["PKT Plant Statuses"], separator=", "
        )

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    widths = {
        "A": 18, "B": 42, "C": 20, "D": 22, "E": 58,
        "F": 18, "G": 14, "H": 24, "I": 80,
    }
    for column, width in widths.items():
        ws.column_dimensions[column].width = width

    apply_pkt_group_borders(ws, groups)
    wb.save(workbook_path)
    return len(rows), pkt_source


# -----------------------------------------------------------------------------
# 08_PKT_CL30N_Check - internal stock API
# -----------------------------------------------------------------------------

STOCK_API_BASE_URL = (
    "https://****"
    "****"
)
VERIFY_INTERNAL_SSL = False

if not VERIFY_INTERNAL_SSL:
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# Lower tier number means higher business priority. Plants in one tier are equal.
PLANT_PRIORITY_TIERS = [
    ["****"],
    ["****", "****"],
    ["****", "****", "****", "****", "****", "****"],
    ["****", "****", "****", "****"],
    ["****", "****", "****", "****"],
    ["****"],
    ["****", "****", "****", "****", "****", "****"],
    ["****", "****", "****", "****"],
    # P7 and Q8 have the same priority as F8.
    ["****", "****", "****"],
]

# Plants in this set are intentionally excluded from stock suggestions.
BANNED_SUGGESTION_PLANTS = {
    "****", "****", "****", "****", "****", "****", "****",
    "****", "****", "****", "****", "****", "****"
}

PLANT_PRIORITY = {
    plant: tier
    for tier, plants in enumerate(PLANT_PRIORITY_TIERS, start=1)
    for plant in plants
}
UNKNOWN_PLANT_PRIORITY = len(PLANT_PRIORITY_TIERS) + 1

NORMAL_RICH_FONT = InlineFont(rFont="Calibri", sz=11)
BOLD_RICH_FONT = InlineFont(rFont="Calibri", sz=11, b=True)
REQUESTED_RICH_FONT = InlineFont(
    rFont="Calibri", sz=11, strike=True, color="808080"
)
UNKNOWN_RICH_FONT = InlineFont(rFont="Calibri", sz=11, i=True)
ERROR_RICH_FONT = InlineFont(rFont="Calibri", sz=11, b=True, color="9C0006")


def parse_revision_sort_value(revision):
    """Return a stable sort key; numeric revisions are newest by number."""
    revision_text = clean_text(revision)
    if revision_text.isdigit():
        return (2, int(revision_text), revision_text)
    numbers = re.findall(r"\d+", revision_text)
    if numbers:
        return (1, tuple(int(number) for number in numbers), revision_text.upper())
    return (0, (), revision_text.upper())


def plant_sort_key(plant):
    plant_text = clean_text(plant).upper()
    return (
        PLANT_PRIORITY.get(plant_text, UNKNOWN_PLANT_PRIORITY),
        plant_text,
    )


def parse_pkt_plants(value):
    """Parse comma/slash/semicolon/newline-separated plants from PKT Plants."""
    plants = set()
    for part in re.split(r"[,/;\n]+", clean_text(value)):
        plant = part.strip().upper()
        if plant:
            plants.add(plant)
    return plants


def format_stock_quantity(quantity):
    quantity = float(quantity)
    if quantity.is_integer():
        return str(int(quantity))
    return f"{quantity:g}"


def get_component_stock(session, component, cache, timeout=20):
    """Query one component and cache the cleaned positive-stock response."""
    component = clean_text(component).upper()
    if not component:
        return []
    if component in cache:
        return cache[component]

    response = session.get(
        f"{STOCK_API_BASE_URL}/{component}",
        verify=VERIFY_INTERNAL_SSL,
        timeout=timeout,
    )
    response.raise_for_status()
    payload = response.json()
    if not isinstance(payload, list):
        raise ValueError(
            f"Expected a JSON list for {component}, got {type(payload).__name__}"
        )

    cleaned = []
    for item in payload:
        if not isinstance(item, dict):
            continue
        plant = clean_text(item.get("plant", "")).upper()
        revision = clean_text(item.get("revision", ""))
        try:
            quantity = float(item.get("quantity", 0) or 0)
        except (TypeError, ValueError):
            quantity = 0.0
        # Do not show banned plants in the recommendation list.
        if plant in BANNED_SUGGESTION_PLANTS:
            continue

        if plant and quantity > 0:
            cleaned.append({
                "plant": plant,
                "revision": revision,
                "quantity": quantity,
            })

    cache[component] = cleaned
    return cleaned


def aggregate_component_stock(stock_entries):
    """Sum duplicate API rows having the same revision and plant."""
    totals = {}
    for entry in stock_entries:
        key = (entry["revision"], entry["plant"])
        totals[key] = totals.get(key, 0.0) + entry["quantity"]
    return [
        {"revision": revision, "plant": plant, "quantity": quantity}
        for (revision, plant), quantity in totals.items()
    ]


def build_stock_rich_text(stock_entries, requested_plants):
    """
    Render latest revision first, then business plant priority.
    Plants already present in PKT Plants remain visible with strikethrough.
    """
    rich_text = CellRichText()
    if not stock_entries:
        rich_text.append(TextBlock(ERROR_RICH_FONT, "No available stock"))
        return rich_text

    by_revision = {}
    for entry in aggregate_component_stock(stock_entries):
        by_revision.setdefault(entry["revision"], []).append(entry)

    revisions = sorted(
        by_revision,
        key=parse_revision_sort_value,
        reverse=True,
    )

    for revision_index, revision in enumerate(revisions):
        if revision_index:
            rich_text.append(TextBlock(NORMAL_RICH_FONT, ", "))
        rich_text.append(TextBlock(BOLD_RICH_FONT, f"Rev. {revision}: "))

        entries = sorted(by_revision[revision], key=lambda item: plant_sort_key(item["plant"]))
        for entry_index, entry in enumerate(entries):
            if entry_index:
                rich_text.append(TextBlock(NORMAL_RICH_FONT, ", "))

            plant = entry["plant"]
            already_requested = plant in requested_plants
            unknown_plant = plant not in PLANT_PRIORITY

            if already_requested:
                run_font = REQUESTED_RICH_FONT
            elif unknown_plant:
                run_font = UNKNOWN_RICH_FONT
            else:
                run_font = NORMAL_RICH_FONT

            label = f"{plant} ({format_stock_quantity(entry['quantity'])})"
            if unknown_plant:
                label += " [Unknown plant]"
            rich_text.append(TextBlock(run_font, label))

    return rich_text


def add_available_stock_to_pkt_sheet(workbook_path, sheet_name=SHEET_PKT_CHECK):
    """
    Add/refresh Column I 'Available Stock' in 08_PKT_CL30N_Check.
    The API is called only for rows whose PKT Control value is NOK.
    """
    workbook_path = Path(workbook_path)
    wb = load_workbook(workbook_path, rich_text=True)

    if sheet_name not in wb.sheetnames:
        print(f"Skipped API stock lookup: missing sheet {sheet_name}")
        return 0

    ws = wb[sheet_name]
    headers = {
        clean_text(cell.value): cell.column
        for cell in ws[1]
        if clean_text(cell.value)
    }
    required = ["PKT Component", "PKT Control", "PKT Plants"]
    missing = [column for column in required if column not in headers]
    if missing:
        print(
            f"Skipped API stock lookup in {sheet_name}: "
            f"missing columns {missing}"
        )
        return 0

    component_col = headers["PKT Component"]
    control_col = headers["PKT Control"]
    plants_col = headers["PKT Plants"]
    stock_col = 9

    header_cell = ws.cell(row=1, column=stock_col, value="Available Stock")
    header_cell.font = Font(bold=True)
    header_cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions[get_column_letter(stock_col)].width = 80

    session = requests.Session()
    cache = {}

    for row_number in range(2, ws.max_row + 1):
        component = clean_text(ws.cell(row_number, component_col).value)
        control = clean_text(ws.cell(row_number, control_col).value).upper()
        requested_plants = parse_pkt_plants(ws.cell(row_number, plants_col).value)
        target = ws.cell(row_number, stock_col)
        target.alignment = Alignment(wrap_text=True, vertical="top")

        if control != "NOK":
            target.value = ""
            continue
        if not component:
            target.value = "Missing PKT Component"
            target.font = Font(bold=True, color="9C0006")
            continue

        try:
            entries = get_component_stock(session, component, cache)
            target.value = build_stock_rich_text(entries, requested_plants)
        except requests.exceptions.Timeout:
            target.value = "API timeout"
            target.font = Font(bold=True, color="9C0006")
        except requests.exceptions.HTTPError as error:
            status = error.response.status_code if error.response is not None else "unknown"
            if status == 400:
                # The API uses HTTP 400 for MATERIAL NOT FOUND.
                target.value = "NO stock"
                target.font = Font(bold=True, color="9C0006")
            else:
                target.value = f"API HTTP error: {status}"
                target.font = Font(bold=True, color="9C0006")
        except requests.exceptions.RequestException as error:
            target.value = f"API request failed: {error}"
            target.font = Font(bold=True, color="9C0006")
        except (ValueError, TypeError) as error:
            target.value = f"Invalid API response: {error}"
            target.font = Font(bold=True, color="9C0006")

    session.close()
    wb.save(workbook_path)
    return len(cache)


# -----------------------------------------------------------------------------
# Sheets 09 and 10
# -----------------------------------------------------------------------------

def find_workflow_zita_source(folder):
    return find_source_file(folder, ["Workflow Zita Style_final.xlsx", "Workflow Zita Style*final*.xlsx"])


def find_awf_jovic_source(folder):
    return find_source_file(folder, ["Raport AWF Jovic_final.xlsx", "Raport AWF Jovic*final*.xlsx"])


def normalize_workflow_id(value):
    value = clean_text(value)
    return value[:-2] if value.endswith(".0") else value


def join_unique_workflow_values(values):
    result = []
    for value in values:
        value = clean_text(value)
        if value and value.lower() != "nan" and value not in result:
            result.append(value)
    return "\n".join(result)


def validate_sheet09_number(value):
    value = clean_text(value)
    if not value:
        return ""
    numbers = re.findall(r"\d+", value)
    if len(numbers) == 1 and len(numbers[0]) == 9 and value == numbers[0]:
        return value
    return "WRONG No."


def validate_sheet09_date(value):
    value = clean_text(value)
    if not value:
        return ""
    if not re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", value):
        return "WRONG Date"
    try:
        datetime.strptime(value, "%d.%m.%Y")
    except ValueError:
        return "WRONG Date"
    return value


def write_workflow_awf_sheet(workbook_path):
    """Join Workflow Zita tasks to AWF details by numeric Workflow/ID."""
    folder = Path(__file__).resolve().parent
    workflow_source = find_workflow_zita_source(folder)
    awf_source = find_awf_jovic_source(folder)

    if workflow_source is None or awf_source is None:
        print(f"Skipped {SHEET_WORKFLOW_AWF}: required source missing")
        return 0, workflow_source, awf_source

    wf = pd.read_excel(workflow_source, dtype=str, engine="openpyxl").fillna("")
    awf = pd.read_excel(awf_source, dtype=str, engine="openpyxl").fillna("")
    wf.columns = [normalize_header(column) for column in wf.columns]
    awf.columns = [normalize_header(column) for column in awf.columns]

    wf_required = ["PLM Status", "Workflow"]
    awf_required = [
        "ID", "Name", "SAP-Nr. ****", "SAP-Nr. ****", "SAP-Nr. ****",
        "SAP-nr. ****", "Workflow_created_start", "Sample_Parts_received",
    ]
    missing_wf = [column for column in wf_required if column not in wf.columns]
    missing_awf = [column for column in awf_required if column not in awf.columns]
    if missing_wf:
        raise ValueError(f"{workflow_source.name} missing required columns: {missing_wf}")
    if missing_awf:
        raise ValueError(f"{awf_source.name} missing required columns: {missing_awf}")

    wf["__key"] = wf["Workflow"].map(normalize_workflow_id)
    awf["__key"] = awf["ID"].map(normalize_workflow_id)
    wf = wf[wf["__key"].str.fullmatch(r"\d{9}", na=False)].copy()
    awf = awf[awf["__key"].str.fullmatch(r"\d{9}", na=False)].copy()

    linked = [
        "Name", "SAP-Nr. ****", "SAP-Nr. ****", "SAP-Nr. ****",
        "SAP-nr. ****", "Workflow_created_start", "Sample_Parts_received",
    ]
    grouped = awf.groupby("__key", sort=False, as_index=False).agg(
        {column: join_unique_workflow_values for column in linked}
    )

    out = wf.merge(grouped, on="__key", how="left", sort=False).fillna("")
    out["Workflow"] = out["__key"]

    columns = ["Workflow", "PLM Status"] + linked
    out = out[columns]

    for column in ["SAP-Nr. ****", "SAP-Nr. ****", "SAP-Nr. ****", "SAP-nr. ****"]:
        out[column] = out[column].map(validate_sheet09_number)
    for column in ["Workflow_created_start", "Sample_Parts_received"]:
        out[column] = out[column].map(validate_sheet09_date)

    out = out.drop_duplicates(keep="first").reset_index(drop=True)
    if out.empty:
        raise ValueError(f"{SHEET_WORKFLOW_AWF} would contain zero matched Workflow rows")

    awf_matches = int(out["Name"].astype(str).str.strip().ne("").sum())
    print(f"Workflow Zita rows with numeric IDs: {len(wf)}")
    print(f"Workflow rows linked to AWF details: {awf_matches}")
    print(f"Added rows to {SHEET_WORKFLOW_AWF}: {len(out)}")

    write_dataframe_to_workbook_sheet(
        workbook_path,
        SHEET_WORKFLOW_AWF,
        out,
        widths={"A": 14, "B": 28, "C": 45},
    )
    return len(out), workflow_source, awf_source


def find_open_orders_new_design_source(folder):
    return find_source_file(folder, ["Open Orders with New Design_final.xlsx", "Open Orders with New Design*final*.xlsx"])


def write_open_orders_new_design_sheet(workbook_path):
    source=find_open_orders_new_design_source(Path(__file__).resolve().parent)
    if source is None:
        print(f"Skipped {SHEET_OPEN_ORDERS_NEW_DESIGN}: source file missing")
        return 0,None
    swb=load_workbook(source,data_only=False)
    sws=swb[swb.sheetnames[0]]
    wb=load_workbook(workbook_path,rich_text=True)
    if SHEET_OPEN_ORDERS_NEW_DESIGN in wb.sheetnames:
        pos=wb.sheetnames.index(SHEET_OPEN_ORDERS_NEW_DESIGN); del wb[SHEET_OPEN_ORDERS_NEW_DESIGN]
    else: pos=len(wb.sheetnames)
    ws=wb.create_sheet(SHEET_OPEN_ORDERS_NEW_DESIGN,pos)
    for row in sws.iter_rows(): ws.append([cell.value for cell in row])
    for cell in ws[1]: cell.font=Font(bold=True)
    for r in range(2,ws.max_row+1): ws.cell(r,1).number_format="dd.mm.yyyy"
    if sws.auto_filter.ref: ws.auto_filter.ref=sws.auto_filter.ref
    wb.save(workbook_path)
    return max(ws.max_row-1,0),source



# -----------------------------------------------------------------------------
# Sheets 11 and 12
# -----------------------------------------------------------------------------

def find_not_loaded_pkt_source(folder):
    return find_source_file(folder, ["Neincarcate in PKT_final.xlsx"])


def find_received_housings_source(folder):
    return find_source_file(folder, ["Carcase receptionate_final.xlsx"])


def read_cl30n_type_map(workbook_path):
    df = pd.read_excel(
        workbook_path,
        sheet_name=SHEET_CL30N,
        dtype=str,
        engine="openpyxl",
    ).fillna("")
    df = ensure_columns(df, ["Connector SAP", "Connector Description"])
    result = {}
    for sap_value, description_value in zip(
        df["Connector SAP"], df["Connector Description"]
    ):
        sap = normalize_connector_sap_key(sap_value)
        sap_type = connector_type(description_value)
        if sap and sap_type in {"****", "****", "****", "****"}:
            result.setdefault(sap, sap_type)
    return result


def apply_sheet11_group_borders(ws, groups):
    thin = Side(style="thin", color="000000")
    no_side = Side(style=None)
    for start_row, end_row in groups:
        for column in (1, 2):
            ws.cell(start_row, column).border = Border(
                left=thin if column == 1 else no_side,
                right=thin if column == 2 else no_side,
                top=thin,
                bottom=thin,
            )
        if end_row > start_row:
            ws.merge_cells(
                start_row=start_row + 1,
                start_column=1,
                end_row=end_row,
                end_column=2,
            )
            ws.cell(start_row + 1, 1).border = Border(
                left=thin, right=thin, top=thin, bottom=thin
            )
        for row_number in range(start_row, end_row + 1):
            for column in range(3, 7):
                ws.cell(row_number, column).border = Border(
                    left=thin if column == 3 else no_side,
                    right=thin if column == 6 else no_side,
                    top=thin if row_number == start_row else no_side,
                    bottom=thin if row_number == end_row else no_side,
                )


def set_stock_api_result(target, session, component, cache):
    """Write the same API result style used by Sheet 08, without strikethrough."""
    try:
        entries = get_component_stock(session, component, cache)
        target.value = build_stock_rich_text(entries, requested_plants=set())
    except requests.exceptions.Timeout:
        target.value = "API timeout"
        target.font = Font(bold=True, color="9C0006")
    except requests.exceptions.HTTPError as error:
        status = error.response.status_code if error.response is not None else "unknown"
        target.value = "NO stock" if status == 400 else f"API HTTP error: {status}"
        target.font = Font(bold=True, color="9C0006")
    except requests.exceptions.RequestException as error:
        target.value = f"API request failed: {error}"
        target.font = Font(bold=True, color="9C0006")
    except (ValueError, TypeError) as error:
        target.value = f"Invalid API response: {error}"
        target.font = Font(bold=True, color="9C0006")


def write_not_loaded_pkt_sheet(workbook_path):
    folder = Path(__file__).resolve().parent
    source = find_not_loaded_pkt_source(folder)
    if source is None:
        print(f"Skipped {SHEET_NOT_LOADED_PKT}: source file missing")
        return 0, None, 0

    df = pd.read_excel(source, dtype=str, engine="openpyxl").fillna("")
    required = [
        "PKT Component", "Connector Quantity", "PKT Reloc. Plant",
        "Connector SAP", "Connector Ordering Date",
    ]
    missing = [column for column in required if column not in df.columns]
    if missing:
        raise ValueError(f"{source.name} missing required columns: {missing}")

    df["Connector SAP"] = df["Connector SAP"].map(normalize_connector_sap_key)
    df["PKT Component"] = df["PKT Component"].map(normalize_component)
    df = df[df["Connector SAP"].ne("") & df["PKT Component"].ne("")].copy()
    type_by_sap = read_cl30n_type_map(workbook_path)

    wb = load_workbook(workbook_path, rich_text=True)
    if SHEET_NOT_LOADED_PKT in wb.sheetnames:
        position = wb.sheetnames.index(SHEET_NOT_LOADED_PKT)
        del wb[SHEET_NOT_LOADED_PKT]
    else:
        position = len(wb.sheetnames)
    ws = wb.create_sheet(SHEET_NOT_LOADED_PKT, position)
    ws.append([
        "Connector SAP", "Connector Type", "PKT Component",
        "Connector Quantity", "PKT Reloc. Plant", "Connector Ordering Date",
    ])

    session = requests.Session()
    session.verify = VERIFY_INTERNAL_SSL
    cache = {}
    groups = []
    try:
        for sap, group in df.groupby("Connector SAP", sort=False):
            start_row = ws.max_row + 1
            sap_type = type_by_sap.get(sap, "Update CL30N")
            for index, (_, row) in enumerate(group.iterrows()):
                component = normalize_component(row["PKT Component"])
                ws.append([
                    sap if index == 0 else "",
                    sap_type if index == 0 else "",
                    component,
                    clean_text(row["Connector Quantity"]),
                    "",
                    format_pkt_date(row["Connector Ordering Date"]),
                ])
                set_stock_api_result(ws.cell(ws.max_row, 5), session, component, cache)
            groups.append((start_row, ws.max_row))
    finally:
        session.close()

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        row[5].number_format = "dd.mm.yyyy"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for column, width in {"A":16,"B":18,"C":22,"D":20,"E":80,"F":24}.items():
        ws.column_dimensions[column].width = width
    apply_sheet11_group_borders(ws, groups)
    row_count = max(ws.max_row - 1, 0)
    wb.save(workbook_path)
    wb.close()
    return row_count, source, len(cache)


def write_received_housings_sheet(workbook_path):
    folder = Path(__file__).resolve().parent
    source = find_received_housings_source(folder)
    if source is None:
        print(f"Skipped {SHEET_RECEIVED_HOUSINGS}: source file missing")
        return 0, None

    df = pd.read_excel(source, dtype=str, engine="openpyxl").fillna("")
    source_columns = [
        "Connector SAP", "Connector Description", "Connector Quantity",
        "SAP Factura", "Received Date", "Comments", "Part missing?",
    ]
    missing = [column for column in source_columns if column not in df.columns]
    if missing:
        raise ValueError(f"{source.name} missing required columns: {missing}")
    output = df[source_columns].copy()
    output.columns = [
        "Connector SAP", "Connector Description", "Connector Quantity",
        "Inregistrat in SAP", "Received Date", "Comments", "Part missing?",
    ]

    wb = load_workbook(workbook_path, rich_text=True)
    if SHEET_RECEIVED_HOUSINGS in wb.sheetnames:
        position = wb.sheetnames.index(SHEET_RECEIVED_HOUSINGS)
        del wb[SHEET_RECEIVED_HOUSINGS]
    else:
        position = len(wb.sheetnames)
    ws = wb.create_sheet(SHEET_RECEIVED_HOUSINGS, position)
    ws.append(list(output.columns))
    for values in output.itertuples(index=False, name=None):
        values = list(values)
        parsed = pd.to_datetime(clean_text(values[4]), errors="coerce", dayfirst=True)
        if not pd.isna(parsed):
            values[4] = parsed.to_pydatetime()
        ws.append(values)

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        row[4].number_format = "dd.mm.yyyy"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for column, width in {"A":16,"B":48,"C":20,"D":22,"E":16,"F":55,"G":20}.items():
        ws.column_dimensions[column].width = width
    row_count = max(ws.max_row - 1, 0)
    wb.save(workbook_path)
    wb.close()
    return row_count, source


# -----------------------------------------------------------------------------
# Sheet 13
# -----------------------------------------------------------------------------

def find_pmk_pmv_orders_source(folder):
    return find_source_file(folder, ["Comenzi **** ****_final.xlsx"])


def write_pmk_pmv_orders_sheet(workbook_path):
    folder = Path(__file__).resolve().parent
    source = find_pmk_pmv_orders_source(folder)
    if source is None:
        print(f"Skipped {SHEET_PMK_PMV_ORDERS}: source file missing")
        return 0, None

    source_df = pd.read_excel(
        source, sheet_name=0, dtype=str, engine="openpyxl"
    ).fillna("")
    required = ["Workflow ID", "Connector SAP", "Data"]
    missing = [column for column in required if column not in source_df.columns]
    if missing:
        raise ValueError(f"{source.name} missing required columns: {missing}")

    workbook = load_workbook(workbook_path, rich_text=True)
    if SHEET_PMK_PMV_ORDERS in workbook.sheetnames:
        position = workbook.sheetnames.index(SHEET_PMK_PMV_ORDERS)
        del workbook[SHEET_PMK_PMV_ORDERS]
    else:
        position = len(workbook.sheetnames)
    worksheet = workbook.create_sheet(SHEET_PMK_PMV_ORDERS, position)
    worksheet.append(required)

    for row in source_df[required].itertuples(index=False, name=None):
        values = list(row)
        parsed_date = pd.to_datetime(
            clean_text(values[2]), errors="coerce", dayfirst=True
        )
        if not pd.isna(parsed_date):
            values[2] = parsed_date.to_pydatetime()
        worksheet.append(values)

    for cell in worksheet[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(
            wrap_text=True, vertical="top", horizontal="center"
        )
    for row in worksheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        row[2].number_format = "dd.mm.yyyy"

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    for column in ("A", "B", "C"):
        worksheet.column_dimensions[column].width = 16

    row_count = max(worksheet.max_row - 1, 0)
    workbook.save(workbook_path)
    workbook.close()
    return row_count, source


# -----------------------------------------------------------------------------
# Dashboard and change-log comparison
# -----------------------------------------------------------------------------

MONITORED_SHEETS = [
    {
        "sheet": SHEET_CL30N,
        "area": "CL30N",
        "metric": "Master connectors",
        "keys": ["Connector SAP"],
    },
    {
        "sheet": SHEET_PO,
        "area": "Purchase Orders",
        "metric": "Purchase-order records",
        "keys": ["PO No.", "Connector SAP", "FOR Plant", "Purch.Req.", "Sales Doc."],
    },
    {
        "sheet": SHEET_ALLOCATION,
        "area": "Allocation",
        "metric": "Allocation checks",
        "keys": ["Connector SAP"],
    },
    {
        "sheet": SHEET_PKT_CHECK,
        "area": "PKT",
        "metric": "PKT component checks",
        "keys": ["PKT Connector SAP", "PKT Component", "PKT Request Date"],
        "forward_fill": ["PKT Connector SAP"],
        "issue_column": "PKT Control",
        "issue_value": "NOK",
        "issue_label": "NOK",
    },
    {
        "sheet": SHEET_WORKFLOW_AWF,
        "area": "Workflow",
        "metric": "Workflow/AWF records",
        "keys": ["Workflow", "PLM Status"],
    },
    {
        "sheet": SHEET_OPEN_ORDERS_NEW_DESIGN,
        "area": "Open Orders",
        "metric": "Open design orders",
        "keys": ["SAP MA KA No.", "Date", "Client Company"],
        "populated_issue_column": "Mapa incompleta",
        "issue_label": "Mapa incompleta",
    },
    {
        "sheet": SHEET_NOT_LOADED_PKT,
        "area": "Neincarcate PKT",
        "metric": "Components not ordered",
        "keys": ["Connector SAP", "PKT Component", "Connector Ordering Date"],
        "forward_fill": ["Connector SAP"],
    },
    {
        "sheet": SHEET_RECEIVED_HOUSINGS,
        "area": "Carcase receptionate",
        "metric": "Received connectors",
        "keys": ["Connector SAP", "Received Date", "Connector Quantity"],
    },
    {
        "sheet": SHEET_PMK_PMV_ORDERS,
        "area": "****/**** Orders",
        "metric": "****/**** orders",
        "keys": ["Workflow ID", "Connector SAP"],
    },
]


def normalize_comparison_value(value):
    """Normalize equivalent Excel values before row comparison."""
    if value is None or pd.isna(value):
        return ""
    if isinstance(value, (datetime, date, pd.Timestamp)):
        return pd.Timestamp(value).strftime("%d.%m.%Y")
    text = clean_text(value)
    if text.lower() == "nan":
        return ""
    if text.endswith(".0"):
        try:
            return str(int(float(text)))
        except Exception:
            pass
    parsed_date = pd.to_datetime(text, errors="coerce", dayfirst=True)
    if not pd.isna(parsed_date) and re.search(r"[./-]", text):
        return parsed_date.strftime("%d.%m.%Y")
    return text


def read_comparison_sheet(workbook_path, sheet_name, forward_fill=None):
    """Read one comparison sheet and return normalized nonblank data rows."""
    workbook_path = Path(workbook_path) if workbook_path else None
    if workbook_path is None or not workbook_path.exists():
        return pd.DataFrame(), False

    try:
        excel_file = pd.ExcelFile(workbook_path, engine="openpyxl")
        if sheet_name not in excel_file.sheet_names:
            return pd.DataFrame(), False
        dataframe = pd.read_excel(
            excel_file,
            sheet_name=sheet_name,
            dtype=object,
        ).fillna("")
    except Exception as error:
        print(f"Warning: Could not read {sheet_name} from {workbook_path.name}: {error}")
        return pd.DataFrame(), False

    dataframe.columns = [normalize_header(column) for column in dataframe.columns]
    dataframe = dataframe.loc[
        dataframe.apply(
            lambda row: any(normalize_comparison_value(value) for value in row),
            axis=1,
        )
    ].copy()

    for column in forward_fill or []:
        if column in dataframe.columns:
            dataframe[column] = (
                dataframe[column]
                .replace("", pd.NA)
                .ffill()
                .fillna("")
            )

    return dataframe.reset_index(drop=True), True


def build_row_counter(dataframe, key_columns):
    """Build a multiset of row identities so duplicate rows are counted safely."""
    if dataframe.empty:
        return Counter()
    missing = [column for column in key_columns if column not in dataframe.columns]
    if missing:
        print(f"Warning: Comparison skipped; missing key columns {missing}")
        return Counter()

    identities = []
    for values in dataframe[key_columns].itertuples(index=False, name=None):
        identity = tuple(normalize_comparison_value(value) for value in values)
        if any(identity):
            identities.append(identity)
    return Counter(identities)


def counter_difference_count(left_counter, right_counter):
    return sum((left_counter - right_counter).values())


def build_issue_counter(dataframe, config):
    """Return row identities currently matching the configured issue rule."""
    if dataframe.empty:
        return Counter()

    if config.get("issue_column"):
        column = config["issue_column"]
        if column not in dataframe.columns:
            return Counter()
        expected = config.get("issue_value", "")
        mask = dataframe[column].map(normalize_comparison_value).str.upper().eq(
            expected.upper()
        )
    elif config.get("populated_issue_column"):
        column = config["populated_issue_column"]
        if column not in dataframe.columns:
            return Counter()
        mask = dataframe[column].map(normalize_comparison_value).ne("")
    else:
        return Counter()

    return build_row_counter(dataframe.loc[mask].copy(), config["keys"])


def append_change_summary(
    rows,
    run_date,
    sheet_name,
    change_type,
    severity,
    old_value,
    new_value,
    comment,
    field_changed="Rows",
):
    rows.append({
        "Run Date": run_date.strftime("%d.%m.%Y"),
        "Source File": sheet_name,
        "Change Type": change_type,
        "Severity": severity,
        "Primary Key": "ROW SUMMARY",
        "Field Changed": field_changed,
        "Old Value": old_value,
        "New Value": new_value,
        "Comment": comment,
    })


def refresh_dashboard_and_change_log(
    workbook_path,
    previous_workbook,
    run_date,
):
    """Populate Sheets 01 and 02 after all operational sheets are complete."""
    workbook_path = Path(workbook_path)
    baseline = previous_workbook is None
    previous_name = (
        "Baseline - no previous CENTRAL snapshot"
        if baseline
        else Path(previous_workbook).name
    )

    dashboard_rows = []
    change_rows = []

    if baseline:
        change_rows.append({
            "Run Date": run_date.strftime("%d.%m.%Y"),
            "Source File": workbook_path.name,
            "Change Type": "BASELINE",
            "Severity": "Information",
            "Primary Key": "BASELINE",
            "Field Changed": "Workbook",
            "Old Value": "",
            "New Value": "Initial snapshot",
            "Comment": (
                "No previous CENTRAL snapshot was available. "
                "Added and removed row counts were initialized to zero."
            ),
        })

    total_added = 0
    total_removed = 0
    total_critical = 0

    for config in MONITORED_SHEETS:
        current_df, current_exists = read_comparison_sheet(
            workbook_path,
            config["sheet"],
            config.get("forward_fill"),
        )
        previous_df, previous_exists = read_comparison_sheet(
            previous_workbook,
            config["sheet"],
            config.get("forward_fill"),
        )

        total_rows = len(current_df) if current_exists else 0
        current_counter = build_row_counter(current_df, config["keys"])
        previous_counter = build_row_counter(previous_df, config["keys"])

        if baseline:
            added_rows = 0
            removed_rows = 0
        else:
            added_rows = counter_difference_count(current_counter, previous_counter)
            removed_rows = counter_difference_count(previous_counter, current_counter)

        total_added += added_rows
        total_removed += removed_rows

        current_issues = build_issue_counter(current_df, config)
        previous_issues = build_issue_counter(previous_df, config)
        current_issue_count = sum(current_issues.values())

        if baseline:
            issue_added = 0
            issue_resolved = 0
        else:
            issue_added = counter_difference_count(current_issues, previous_issues)
            issue_resolved = counter_difference_count(previous_issues, current_issues)

        total_critical += current_issue_count

        issue_parts = [
            f"Added: {added_rows}",
            f"Removed: {removed_rows}",
        ]
        issue_label = config.get("issue_label")
        if issue_label:
            issue_parts.extend([
                f"{issue_label} added: {issue_added}",
                f"{issue_label} resolved: {issue_resolved}",
            ])

        if not current_exists:
            notes = "Current sheet missing"
        elif baseline:
            notes = "Baseline - no previous CENTRAL snapshot"
        elif not previous_exists:
            notes = f"Compared with {previous_name}; sheet absent previously"
        else:
            notes = f"Compared with {previous_name}"

        dashboard_rows.append({
            "Area": config["area"],
            "Metric": config["metric"],
            "Count": total_rows,
            "Critical Count": current_issue_count if issue_label else 0,
            "Last Run Date": run_date.strftime("%d.%m.%Y"),
            "Open Issues": " | ".join(issue_parts),
            "Notes": notes,
        })

        if not baseline:
            previous_total = len(previous_df) if previous_exists else 0
            if added_rows:
                append_change_summary(
                    change_rows,
                    run_date,
                    config["sheet"],
                    "ADDED",
                    "Information",
                    previous_total,
                    total_rows,
                    f"{added_rows} row(s) added",
                )
            if removed_rows:
                append_change_summary(
                    change_rows,
                    run_date,
                    config["sheet"],
                    "REMOVED",
                    "Warning",
                    previous_total,
                    total_rows,
                    f"{removed_rows} row(s) removed",
                )
            if issue_label and issue_added:
                append_change_summary(
                    change_rows,
                    run_date,
                    config["sheet"],
                    "STATUS_CHANGED",
                    "Warning",
                    sum(previous_issues.values()),
                    current_issue_count,
                    f"{issue_added} new {issue_label} case(s)",
                    field_changed=issue_label,
                )
            if issue_label and issue_resolved:
                append_change_summary(
                    change_rows,
                    run_date,
                    config["sheet"],
                    "STATUS_CHANGED",
                    "Information",
                    sum(previous_issues.values()),
                    current_issue_count,
                    f"{issue_resolved} {issue_label} case(s) resolved",
                    field_changed=issue_label,
                )

    dashboard_rows.insert(0, {
        "Area": "Workbook",
        "Metric": "Comparison summary",
        "Count": sum(row["Count"] for row in dashboard_rows),
        "Critical Count": total_critical,
        "Last Run Date": run_date.strftime("%d.%m.%Y"),
        "Open Issues": f"Added: {total_added} | Removed: {total_removed}",
        "Notes": previous_name,
    })

    dashboard_columns = [
        "Area", "Metric", "Count", "Critical Count",
        "Last Run Date", "Open Issues", "Notes",
    ]
    change_columns = [
        "Run Date", "Source File", "Change Type", "Severity",
        "Primary Key", "Field Changed", "Old Value", "New Value", "Comment",
    ]

    workbook = load_workbook(workbook_path, rich_text=True)
    dashboard_position = (
        workbook.sheetnames.index(SHEET_DASHBOARD)
        if SHEET_DASHBOARD in workbook.sheetnames
        else 0
    )
    change_position = (
        workbook.sheetnames.index(SHEET_CHANGE_LOG)
        if SHEET_CHANGE_LOG in workbook.sheetnames
        else 1
    )

    if SHEET_DASHBOARD in workbook.sheetnames:
        del workbook[SHEET_DASHBOARD]
    if SHEET_CHANGE_LOG in workbook.sheetnames:
        del workbook[SHEET_CHANGE_LOG]

    dashboard_ws = workbook.create_sheet(SHEET_DASHBOARD, dashboard_position)
    dashboard_ws.append(dashboard_columns)
    for row in dashboard_rows:
        dashboard_ws.append([row[column] for column in dashboard_columns])

    change_ws = workbook.create_sheet(SHEET_CHANGE_LOG, change_position)
    change_ws.append(change_columns)
    for row in change_rows:
        change_ws.append([row[column] for column in change_columns])

    style_sheet(dashboard_ws)
    style_sheet(change_ws)
    dashboard_widths = {
        "A": 24, "B": 30, "C": 14, "D": 16,
        "E": 16, "F": 62, "G": 48,
    }
    for column, width in dashboard_widths.items():
        dashboard_ws.column_dimensions[column].width = width
    change_widths = {
        "A": 16, "B": 34, "C": 18, "D": 16, "E": 20,
        "F": 24, "G": 16, "H": 16, "I": 55,
    }
    for column, width in change_widths.items():
        change_ws.column_dimensions[column].width = width

    workbook.save(workbook_path)
    workbook.close()
    return len(dashboard_rows), len(change_rows)


# -----------------------------------------------------------------------------
# Daily snapshots and Main
# -----------------------------------------------------------------------------

CENTRAL_FILE_PATTERN = re.compile(r"^CENTRAL(\d{8})\.xlsx$", re.IGNORECASE)


def central_snapshot_path(all_folder, snapshot_date):
    return Path(all_folder) / f"CENTRAL{snapshot_date.strftime('%Y%m%d')}.xlsx"


def find_previous_central_snapshot(all_folder, current_date):
    """Return the latest valid CENTRAL snapshot dated before current_date."""
    all_folder = Path(all_folder)
    candidates = []

    if not all_folder.exists():
        return None

    for file_path in all_folder.glob("CENTRAL*.xlsx"):
        if file_path.name.startswith("~$"):
            continue

        match = CENTRAL_FILE_PATTERN.fullmatch(file_path.name)
        if not match:
            continue

        try:
            file_date = datetime.strptime(match.group(1), "%Y%m%d").date()
        except ValueError:
            continue

        if file_date < current_date:
            candidates.append((file_date, file_path))

    return max(candidates, key=lambda item: item[0])[1] if candidates else None


def prepare_daily_paths(script_folder, current_date):
    """
    Determine today's output and latest earlier snapshot.

    The previous snapshot is reference-only. Today's workbook is always built
    fresh from the current *_final.xlsx inputs. A same-day rerun replaces only
    today's file and leaves all earlier snapshots untouched.
    """
    all_folder = Path(script_folder) / "ALL"
    all_folder.mkdir(parents=True, exist_ok=True)

    current_workbook = central_snapshot_path(all_folder, current_date)
    previous_workbook = find_previous_central_snapshot(all_folder, current_date)

    if current_workbook.exists():
        current_workbook.unlink()

    return current_workbook, previous_workbook


def main():
    parser = argparse.ArgumentParser(
        description="Create a fresh daily CENTRALYYYYMMDD.xlsx workbook in Output/ALL."
    )
    parser.add_argument(
        "--run-date",
        help="Optional run date in YYYYMMDD format. Default: computer current date.",
    )
    args = parser.parse_args()

    if args.run_date:
        try:
            run_date = datetime.strptime(args.run_date, "%Y%m%d").date()
        except ValueError as error:
            raise ValueError("--run-date must use YYYYMMDD format") from error
    else:
        run_date = date.today()

    script_folder = Path(__file__).resolve().parent
    workbook_path, previous_workbook = prepare_daily_paths(script_folder, run_date)

    if previous_workbook:
        print(f"Previous snapshot selected for future comparison: {previous_workbook}")
    else:
        print("Previous snapshot: none (baseline run)")

    # Build today's workbook from current source files, not from a copy of the
    # prior snapshot. This prevents a corrupted/locked OneDrive snapshot from
    # breaking today's workbook creation.
    sources = create_centralized_workbook(workbook_path)
    print(f"Created today's workbook fresh from current inputs: {workbook_path}")
    for sheet_name, source in sources.items():
        print(f"  {sheet_name}: {source}")

    stock_rows, lx03_source = write_stock_md07_locations_sheet(workbook_path)
    print(f"Refreshed {SHEET_STOCK} with LX03 locations: {stock_rows} rows")
    if lx03_source:
        print(f"  LX03 source: {lx03_source}")

    rows = write_po_allocation_sheet(workbook_path)
    print(f"Added/refreshed {SHEET_ALLOCATION}: {rows} rows")

    coois_rows = write_coois_planned_order_link_sheet(workbook_path)
    print(f"Added/refreshed {SHEET_COOIS_LINK}: {coois_rows} rows")

    pkt_rows, pkt_source = write_pkt_cl30n_check_sheet(workbook_path)
    if pkt_source:
        print(f"Added/refreshed {SHEET_PKT_CHECK}: {pkt_rows} rows")
        print(f"  PKT source: {pkt_source}")

    queried_components = add_available_stock_to_pkt_sheet(
        workbook_path,
        sheet_name=SHEET_PKT_CHECK,
    )
    if queried_components:
        print(
            f"Added/refreshed API stock recommendations in {SHEET_PKT_CHECK}: "
            f"{queried_components} unique components queried"
        )

    workflow_awf_rows, workflow_source, awf_source = write_workflow_awf_sheet(
        workbook_path
    )
    if workflow_source and awf_source:
        print(f"Added/refreshed {SHEET_WORKFLOW_AWF}: {workflow_awf_rows} rows")

    open_orders_rows, open_orders_source = write_open_orders_new_design_sheet(
        workbook_path
    )
    if open_orders_source:
        print(
            f"Added/refreshed {SHEET_OPEN_ORDERS_NEW_DESIGN}: "
            f"{open_orders_rows} rows"
        )

    sheet11_rows, sheet11_source, sheet11_queries = write_not_loaded_pkt_sheet(
        workbook_path
    )
    if sheet11_source:
        print(f"Added/refreshed {SHEET_NOT_LOADED_PKT}: {sheet11_rows} rows")
        print(f"  API stock queries: {sheet11_queries} unique components")

    sheet12_rows, sheet12_source = write_received_housings_sheet(workbook_path)
    if sheet12_source:
        print(f"Added/refreshed {SHEET_RECEIVED_HOUSINGS}: {sheet12_rows} rows")

    sheet13_rows, sheet13_source = write_pmk_pmv_orders_sheet(workbook_path)
    if sheet13_source:
        print(f"Added/refreshed {SHEET_PMK_PMV_ORDERS}: {sheet13_rows} rows")

    dashboard_rows, change_rows = refresh_dashboard_and_change_log(
        workbook_path,
        previous_workbook,
        run_date,
    )
    print(f"Refreshed {SHEET_DASHBOARD}: {dashboard_rows} rows")
    print(f"Refreshed {SHEET_CHANGE_LOG}: {change_rows} rows")

    print(f"Workbook ready: {workbook_path}")


if __name__ == "__main__":
    main()
