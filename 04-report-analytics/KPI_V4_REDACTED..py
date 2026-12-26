# NOTICE: REDACTED PORTFOLIO COPY
# Sensitive organizational paths, supplier identifiers and category values are replaced with "****".
# Original processing structure and execution order are preserved.
# Demonstration only; not intended for execution.

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
from statistics import mean
import re

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# ============================================================
# PATHS AND BUSINESS RULES
# ============================================================
BASE_FOLDER = Path(r"****")
EXPORT_FOLDER = BASE_FOLDER / "Exporturi SAP"
OUTPUT_FOLDER = BASE_FOLDER / "Rapoarte KPI"

ZQME_FILE_NAME = "ZQME001.xlsx"
MB51_FILE_NAME = "MB51.xlsx"
SUPPLIER_CODE = "****"
MOVEMENT_TYPE = "101"
PROGRESS_EVERY = 25000

# ZQME001 columns
Z_PO = 1          # A Pur. Doc.
Z_DATE = 4        # D Doc. Date
Z_MATERIAL = 9    # I Material
Z_DESCRIPTION = 10  # J Short Text
Z_SUPPLIER = 12   # L Supplier

# MB51 columns
M_DATE = 5        # E Posting Date
M_MOVEMENT = 8    # H Movement Type
M_MATERIAL = 10   # J Material
M_DESCRIPTION = 11  # K Material Description
M_PO = 12         # L Purchase order


def clean_text(value) -> str:
    return "" if value is None else str(value).strip().upper()


def normalize_key_value(value):
    if value is None or str(value).strip() == "":
        return None
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip()
    try:
        number = float(text)
        if number.is_integer():
            return str(int(number))
    except (TypeError, ValueError):
        pass
    return text.upper()


def parse_date(value):
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    for fmt in ("%d/%m/%Y", "%d.%m.%Y", "%Y-%m-%d", "%m/%d/%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def ask_date(label: str) -> date:
    while True:
        parsed = parse_date(input(f"{label} (DD/MM/YYYY): ").strip())
        if parsed:
            return parsed
        print("Data nu este valida. Exemplu: 02/11/2026")


def has_prefix(value, prefixes: tuple[str, ...]) -> bool:
    return clean_text(value).startswith(prefixes)


def find_export(file_name: str) -> Path:
    # Only read SAP exports from the designated Exporturi SAP folder.
    export_path = EXPORT_FOLDER / file_name
    if export_path.is_file():
        return export_path
    raise FileNotFoundError(
        f"Nu a fost gasit {file_name}. Verificat in:\n{export_path}"
    )


def cell_value(row, one_based_column):
    index = one_based_column - 1
    return row[index] if len(row) > index else None


# ============================================================
# ZQME001: ORDER COUNTS + ORDER-DATE LOOKUP
# ============================================================
def analyze_zqme(zqme_path: Path, start_date: date, end_date: date):
    ordered_pmm = 0
    ordered_pmo = 0
    order_date_lookup = {}
    duplicate_keys = 0

    workbook = load_workbook(zqme_path, data_only=True, read_only=True)
    worksheet = workbook.active

    for row in worksheet.iter_rows(min_row=2, values_only=True):
        po = cell_value(row, Z_PO)
        doc_date = parse_date(cell_value(row, Z_DATE))
        material = cell_value(row, Z_MATERIAL)
        description = cell_value(row, Z_DESCRIPTION)
        supplier = cell_value(row, Z_SUPPLIER)

        # Build Tabelle1-equivalent lookup for cycle time.
        key = (normalize_key_value(material), normalize_key_value(po))
        if None not in key and doc_date is not None:
            if key not in order_date_lookup:
                order_date_lookup[key] = doc_date
            else:
                duplicate_keys += 1
                # Same material + PO should normally have the same PO date.
                # Keep the oldest valid document date if the export differs.
                order_date_lookup[key] = min(order_date_lookup[key], doc_date)

        # Ordered KPI rules remain unchanged from KPI V3.
        if doc_date is None or not (start_date <= doc_date <= end_date):
            continue
        if clean_text(supplier) != SUPPLIER_CODE:
            continue
        if normalize_key_value(material) is None:
            continue

        if has_prefix(description, ("****", "****")):
            ordered_pmm += 1
        elif has_prefix(description, ("****",)):
            ordered_pmo += 1

    workbook.close()
    return ordered_pmm, ordered_pmo, order_date_lookup, duplicate_keys


# ============================================================
# MB51: RECEIVED COUNTS + CYCLE TIME
# ============================================================
def analyze_mb51(
    mb51_path: Path,
    order_date_lookup: dict,
    start_date: date,
    end_date: date,
):
    received_pmm = 0
    received_pmo = 0
    cycle_pmm_values = []
    cycle_pmo_values = []
    missing_zqme_match_pmm = 0
    missing_zqme_match_pmo = 0
    negative_cycles = 0

    workbook = load_workbook(mb51_path, data_only=True, read_only=True)
    worksheet = workbook.active
    total_rows = max(worksheet.max_row - 1, 0)

    for processed, row in enumerate(worksheet.iter_rows(min_row=2, values_only=True), start=1):
        if processed % PROGRESS_EVERY == 0:
            print(f"MB51: {processed:,}/{total_rows:,} randuri verificate")

        posting_date = parse_date(cell_value(row, M_DATE))
        movement = normalize_key_value(cell_value(row, M_MOVEMENT))
        material = cell_value(row, M_MATERIAL)
        description = cell_value(row, M_DESCRIPTION)
        po = cell_value(row, M_PO)

        if movement != MOVEMENT_TYPE:
            continue
        if posting_date is None or not (start_date <= posting_date <= end_date):
            continue
        if normalize_key_value(material) is None:
            continue

        is_pmm = has_prefix(description, ("****", "****"))
        is_pmo = has_prefix(description, ("****",))
        if not is_pmm and not is_pmo:
            continue

        # Same received-row counting principle as Tabelle1/KPI V3.
        if is_pmm:
            received_pmm += 1
        else:
            received_pmo += 1

        # Recreate Tabelle1 E by matching ZQME001 I+A to MB51 J+L.
        key = (normalize_key_value(material), normalize_key_value(po))
        order_date = order_date_lookup.get(key)
        if order_date is None:
            if is_pmm:
                missing_zqme_match_pmm += 1
            else:
                missing_zqme_match_pmo += 1
            continue

        cycle_days = (posting_date - order_date).days
        if cycle_days < 0:
            negative_cycles += 1
            continue

        if is_pmm:
            cycle_pmm_values.append(cycle_days)
        else:
            cycle_pmo_values.append(cycle_days)

    workbook.close()

    avg_pmm = round(mean(cycle_pmm_values)) if cycle_pmm_values else 0
    avg_pmo = round(mean(cycle_pmo_values)) if cycle_pmo_values else 0

    return {
        "received_pmm": received_pmm,
        "received_pmo": received_pmo,
        "cycle_pmm": avg_pmm,
        "cycle_pmo": avg_pmo,
        "cycle_rows_pmm": len(cycle_pmm_values),
        "cycle_rows_pmo": len(cycle_pmo_values),
        "missing_match_pmm": missing_zqme_match_pmm,
        "missing_match_pmo": missing_zqme_match_pmo,
        "negative_cycles": negative_cycles,
    }


def safe_filename(name: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*]', "_", name).strip().rstrip(".")
    return cleaned or "KPI"


# ============================================================
# REPORT: SAME KPI V3 LAYOUT
# ============================================================
def create_report(output_path: Path, values: dict, start_date: date, end_date: date):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Connector Management"
    worksheet.sheet_view.showGridLines = False

    worksheet["A1"] = "Interval analizat"
    worksheet["B1"] = start_date
    worksheet["C1"] = end_date
    worksheet["B1"].number_format = "dd.mm.yyyy"
    worksheet["C1"].number_format = "dd.mm.yyyy"

    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in worksheet[1][0:3]:
        cell.fill = header_fill
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    worksheet.row_dimensions[1].height = 24
    worksheet.row_dimensions[2].height = 10

    rows = [
        ["Connector Management", "sap nr Carcase noi comandate PMM", "numere sap-nr din comenzile catre DIS (pcs)", values["ordered_pmm"], "pcs"],
        [None, "carcase noi primite PMM", "numere sap primite din facturi/receptii dis (pcs)", values["received_pmm"], "pcs"],
        [None, "Cycle time carcase primite PMM", "nr zile dintre data factura si data comanda in sap (sau data notificare workflow) (days)", values["cycle_pmm"], "days"],
        [None, None, None, None, None],
        ["Connector Management", "Carcase noi comandate PMO", "numere sap-nr din comenzile prin PKT (pcs)", values["ordered_pmo"], "pcs"],
        [None, "carcase noi primite PMO", "numere sap primite din avize, colete (pcs)", values["received_pmo"], "pcs"],
        [None, "Cycle time carcase primite PMO", "nr zile intre data receptiei colet si data comanda pkt (sau data notificare workflow) (days)", values["cycle_pmo"], "days"],
    ]

    for row_number, row_values in enumerate(rows, start=3):
        for column_number, value in enumerate(row_values, start=1):
            worksheet.cell(row_number, column_number, value)

    worksheet.merge_cells("A3:A5")
    worksheet.merge_cells("A7:A9")

    pale_green = PatternFill("solid", fgColor="EAF4EF")
    thin_gray = Side(style="thin", color="B7C9C0")
    medium_green = Side(style="medium", color="2D6A4F")
    separator = Side(style="medium", color="000000")
    data_rows = (3, 4, 5, 7, 8, 9)

    for row_number in data_rows:
        for column_number in range(1, 6):
            cell = worksheet.cell(row_number, column_number)
            cell.fill = pale_green
            cell.font = Font(name="Calibri", size=11, bold=(column_number == 1))
            cell.alignment = Alignment(
                horizontal="left" if column_number in (1, 2, 3) else "center",
                vertical="center",
                wrap_text=True,
            )
            cell.border = Border(bottom=thin_gray)

    for column_number in range(1, 6):
        worksheet.cell(3, column_number).border = Border(top=medium_green, bottom=thin_gray)
        worksheet.cell(5, column_number).border = Border(bottom=medium_green)
        worksheet.cell(7, column_number).border = Border(top=medium_green, bottom=thin_gray)
        worksheet.cell(9, column_number).border = Border(bottom=medium_green)
        worksheet.cell(6, column_number).border = Border(top=separator, bottom=separator)

    for row_number in data_rows:
        left_cell = worksheet.cell(row_number, 1)
        right_cell = worksheet.cell(row_number, 5)
        left_cell.border = Border(left=medium_green, top=left_cell.border.top, bottom=left_cell.border.bottom)
        right_cell.border = Border(right=medium_green, top=right_cell.border.top, bottom=right_cell.border.bottom)
        worksheet.row_dimensions[row_number].height = 44
        worksheet.cell(row_number, 4).number_format = "0"

    worksheet.row_dimensions[6].height = 12
    worksheet.column_dimensions["A"].width = 20
    worksheet.column_dimensions["B"].width = 43
    worksheet.column_dimensions["C"].width = 66
    worksheet.column_dimensions["D"].width = 12
    worksheet.column_dimensions["E"].width = 10
    worksheet.freeze_panes = "A3"
    worksheet.print_area = "A1:E9"
    worksheet.page_setup.orientation = "landscape"
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 1

    workbook.save(output_path)


def main():
    print("Generator KPI V4 - exporturi SAP externe")
    start_date = ask_date("Data de inceput")
    end_date = ask_date("Data de sfarsit")
    if end_date < start_date:
        start_date, end_date = end_date, start_date
        print("Datele au fost inversate automat.")

    zqme_path = find_export(ZQME_FILE_NAME)
    mb51_path = find_export(MB51_FILE_NAME)
    print(f"ZQME001: {zqme_path}")
    print(f"MB51:     {mb51_path}")

    print("\nEtapa 1/2: ZQME001 - comenzi si lookup pentru Data PO...")
    ordered_pmm, ordered_pmo, order_lookup, duplicate_zqme_keys = analyze_zqme(
        zqme_path, start_date, end_date
    )

    print("Etapa 2/2: MB51 - receptii si cycle time...")
    receipt_results = analyze_mb51(mb51_path, order_lookup, start_date, end_date)

    values = {
        "ordered_pmm": ordered_pmm,
        "received_pmm": receipt_results["received_pmm"],
        "cycle_pmm": receipt_results["cycle_pmm"],
        "ordered_pmo": ordered_pmo,
        "received_pmo": receipt_results["received_pmo"],
        "cycle_pmo": receipt_results["cycle_pmo"],
    }

    print("\nRezultate calculate:")
    print(f"1. Carcase noi comandate PMM/PMK: {ordered_pmm}")
    print(f"2. Carcase noi primite PMM/PMK: {receipt_results['received_pmm']}")
    print(f"3. Cycle time PMM/PMK: {receipt_results['cycle_pmm']} zile ({receipt_results['cycle_rows_pmm']} randuri valide)")
    print(f"4. Carcase noi comandate PMO: {ordered_pmo}")
    print(f"5. Carcase noi primite PMO: {receipt_results['received_pmo']}")
    print(f"6. Cycle time PMO: {receipt_results['cycle_pmo']} zile ({receipt_results['cycle_rows_pmo']} randuri valide)")
    print("\nControl date:")
    print(f"- Receptii PMM/PMK fara match Material + PO in ZQME001: {receipt_results['missing_match_pmm']}")
    print(f"- Receptii PMO fara match Material + PO in ZQME001: {receipt_results['missing_match_pmo']}")
    print(f"- Cycle time negativ exclus: {receipt_results['negative_cycles']}")
    print(f"- Chei duplicate Material + PO in ZQME001: {duplicate_zqme_keys}")

    iso_year, iso_week, _ = start_date.isocalendar()
    default_name = f"KPI Saptamana {iso_week} {iso_year}"
    entered_name = input(f"\nCum doresti sa salvezi KPI-ul? [{default_name}]: ").strip()
    final_name = safe_filename(entered_name or default_name)
    if not final_name.lower().endswith(".xlsx"):
        final_name += ".xlsx"

    OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)
    output_path = OUTPUT_FOLDER / final_name
    create_report(output_path, values, start_date, end_date)
    print(f"\nKPI salvat cu succes:\n{output_path}")
    input("Apasa Enter pentru inchidere...")


if __name__ == "__main__":
    try:
        main()
    except PermissionError as error:
        print("\nEROARE: Inchide fisierele Excel si ruleaza din nou.")
        print(error)
        input("Apasa Enter pentru inchidere...")
    except KeyboardInterrupt:
        print("\nProces oprit de utilizator.")
    except Exception as error:
        print(f"\nEROARE {type(error).__name__}: {error}")
        input("Apasa Enter pentru inchidere...")
