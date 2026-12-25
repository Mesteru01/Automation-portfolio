# NOTICE: REDACTED PORTFOLIO COPY
# Sensitive organizational values have been replaced with "****".
# Function structure and processing order are retained; this copy is not runnable.
# Publication requires an independent confidentiality review.

from pathlib import Path
import shutil
import tempfile
import time
import gc
import pandas as pd
from openpyxl import load_workbook
import re
import win32com.client as win32

from builtins import (
    enumerate,
    str,
    len,
    max,
    min,
    range,
    PermissionError,
    print,
    Exception,
    set,
    int,
    sorted,
    sum,
    list,
    dict,
    tuple,
    bool,
    float,
    FileNotFoundError,
    ValueError,
)


def format_excel_sheet(
    workbook,
    worksheet,
    output_df,
    wrap_columns=None,
    freeze_header=True,
    add_filter=True,
    min_width=8,
    max_width=80,
    max_row_height=180,
    padding=2
):
    """
    General Excel formatting helper.

    It:
    - formats headers
    - autofits columns
    - wraps selected columns
    - adjusts row heights for multiline cells
    - freezes the header row
    - adds Excel filter dropdowns
    """
    if wrap_columns is None:
        wrap_columns = []

    header_format = workbook.add_format({
        "bold": True,
        "text_wrap": True,
        "valign": "top"
    })

    text_format = workbook.add_format({
        "text_wrap": False,
        "valign": "top"
    })

    wrap_format = workbook.add_format({
        "text_wrap": True,
        "valign": "top"
    })

    for column_number, column_name in enumerate(output_df.columns):
        worksheet.write(0, column_number, column_name, header_format)

    for column_number, column_name in enumerate(output_df.columns):
        values = output_df[column_name].fillna("").astype(str).tolist()
        longest = len(str(column_name))

        for value in values:
            for line in str(value).split("\n"):
                longest = max(longest, len(line))

        width = min(max(longest + padding, min_width), max_width)

        if column_name in wrap_columns:
            worksheet.set_column(column_number, column_number, width, wrap_format)
        else:
            worksheet.set_column(column_number, column_number, width, text_format)

    if freeze_header:
        worksheet.freeze_panes(1, 0)

    if add_filter:
        worksheet.autofilter(
            0,
            0,
            len(output_df),
            len(output_df.columns) - 1
        )

    for row_index, row in output_df.iterrows():
        max_lines = 1

        for column_name in output_df.columns:
            value = str(row[column_name])
            line_count = value.count("\n") + 1
            max_lines = max(max_lines, line_count)

        row_height = min(max(15, max_lines * 15), max_row_height)
        worksheet.set_row(row_index + 1, row_height)


SENSITIVITY_TEMPLATE = (
    Path(__file__).parent.parent
    / "Training grounds"
    / "Sensitivity label.xlsx"
)

TEMP_EXCEL_FOLDER = Path(tempfile.gettempdir()) / "Python_Project_Excel_Temp"
TEMP_EXCEL_FOLDER.mkdir(exist_ok=True)


def safe_delete_file(file_path, retries=1, delay=0.2):
    file_path = Path(file_path)

    if not file_path.exists():
        return True

    for attempt in range(1, retries + 1):
        try:
            file_path.unlink()
            return True
        except PermissionError:
            gc.collect()
            time.sleep(delay)

    return False


def get_temporary_unlabeled_file(output_file):
    output_file = Path(output_file)

    stable_temp_file = TEMP_EXCEL_FOLDER / (
        output_file.stem + "_unlabeled_temp.xlsx"
    )

    if safe_delete_file(stable_temp_file):
        return stable_temp_file

    timestamp = time.strftime("%Y%m%d_%H%M%S")
    fallback_temp_file = TEMP_EXCEL_FOLDER / (
        output_file.stem + f"_unlabeled_temp_{timestamp}.xlsx"
    )

    print(f"Warning: Previous temp file is still in use: {stable_temp_file}")
    print(f"Using temporary file instead: {fallback_temp_file}")

    return fallback_temp_file


def replace_file_safely(source_file, destination_file, retries=12, delay=0.5):
    """Copy source over destination after Windows releases any stale file lock."""
    source_file = Path(source_file)
    destination_file = Path(destination_file)
    destination_file.parent.mkdir(parents=True, exist_ok=True)

    last_error = None

    for attempt in range(1, retries + 1):
        try:
            if destination_file.exists():
                destination_file.unlink()

            shutil.copy2(source_file, destination_file)
            return
        except PermissionError as error:
            last_error = error
            gc.collect()
            time.sleep(delay)

    raise PermissionError(
        f"Could not replace locked output file after {retries} attempts: "
        f"{destination_file}"
    ) from last_error


def workbook_content_signature(file_path):
    """
    Return a lightweight but reliable workbook signature.

    The signature compares sheet names, dimensions, headers, and selected data
    rows. It is designed to detect stale Excel COM content without reading every
    worksheet cell into memory.
    """
    file_path = Path(file_path)
    workbook = load_workbook(
        file_path,
        read_only=True,
        data_only=False,
    )

    signature = []

    try:
        for worksheet in workbook.worksheets:
            max_row = worksheet.max_row or 0
            max_column = worksheet.max_column or 0

            sample_rows = []
            if max_row >= 1:
                row_numbers = {
                    1,
                    2,
                    3,
                    max(1, max_row // 2),
                    max(1, max_row - 1),
                    max_row,
                }

                for row_number in sorted(row_numbers):
                    if row_number > max_row:
                        continue

                    values = []
                    for cell in worksheet.iter_rows(
                        min_row=row_number,
                        max_row=row_number,
                        min_col=1,
                        max_col=max_column,
                        values_only=True,
                    ):
                        values = [
                            "" if value is None else str(value)
                            for value in cell
                        ]
                    sample_rows.append((row_number, tuple(values)))

            signature.append(
                (
                    worksheet.title,
                    max_row,
                    max_column,
                    tuple(sample_rows),
                )
            )
    finally:
        workbook.close()

    return tuple(signature)


def validate_output_matches_source(source_file, candidate_file):
    """Confirm that Excel COM did not save stale content into the output."""
    source_file = Path(source_file)
    candidate_file = Path(candidate_file)

    if not candidate_file.exists():
        return False, f"Output file was not created: {candidate_file}"

    try:
        source_signature = workbook_content_signature(source_file)
        candidate_signature = workbook_content_signature(candidate_file)
    except Exception as error:
        return False, f"Could not validate workbook content: {error}"

    if source_signature != candidate_signature:
        return (
            False,
            "Workbook content does not match the transformed temporary file. "
            "Excel may have saved stale content from another workbook.",
        )

    return True, ""


def save_with_sensitivity_label_from_template(unlabeled_file, final_file, template_file):
    """
    Save through a sensitivity-labeled template when Excel COM is available.

    Excel writes to a local temporary labeled workbook first. The final OneDrive
    file is replaced only after every COM workbook has been closed and Excel has
    quit. If labeling fails, the unlabeled workbook is copied after COM cleanup.
    """
    unlabeled_file = Path(unlabeled_file)
    final_file = Path(final_file)
    template_file = Path(template_file)

    labeled_temp_file = TEMP_EXCEL_FOLDER / (
        final_file.stem + "_labeled_temp.xlsx"
    )

    safe_delete_file(labeled_temp_file, retries=5, delay=0.3)

    excel = None
    source_workbook = None
    target_workbook = None
    source_sheet = None
    copied_sheet = None
    label_error = None
    labeled_successfully = False

    try:
        if not template_file.exists():
            raise FileNotFoundError(
                f"Sensitivity template not found: {template_file}"
            )

        shutil.copy2(template_file, labeled_temp_file)

        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        source_workbook = excel.Workbooks.Open(
            str(unlabeled_file.resolve()),
            UpdateLinks=0,
            ReadOnly=True,
        )
        target_workbook = excel.Workbooks.Open(
            str(labeled_temp_file.resolve()),
            UpdateLinks=0,
            ReadOnly=False,
        )

        source_sheet = source_workbook.Worksheets(1)
        source_sheet.Copy(Before=target_workbook.Worksheets(1))
        copied_sheet = target_workbook.Worksheets(1)

        while target_workbook.Worksheets.Count > 1:
            target_workbook.Worksheets(2).Delete()

        copied_sheet.Name = "Sheet1"
        target_workbook.Save()

        # Close the target workbook before validating it with openpyxl.
        target_workbook.Close(SaveChanges=True)
        target_workbook = None

        valid_output, validation_reason = validate_output_matches_source(
            unlabeled_file,
            labeled_temp_file,
        )

        if not valid_output:
            raise ValueError(validation_reason)

        labeled_successfully = True

    except Exception as error:
        label_error = error

    finally:
        # Release worksheet COM references before closing their workbooks.
        copied_sheet = None
        source_sheet = None

        try:
            if source_workbook is not None:
                source_workbook.Close(SaveChanges=False)
        except Exception:
            pass

        try:
            if target_workbook is not None:
                target_workbook.Close(SaveChanges=labeled_successfully)
        except Exception:
            pass

        source_workbook = None
        target_workbook = None

        try:
            if excel is not None:
                excel.CutCopyMode = False
                excel.Quit()
        except Exception:
            pass

        excel = None
        gc.collect()
        time.sleep(1.0)

    if labeled_successfully and labeled_temp_file.exists():
        replace_file_safely(
            labeled_temp_file,
            final_file,
            retries=12,
            delay=0.5,
        )

        final_is_valid, final_validation_reason = validate_output_matches_source(
            unlabeled_file,
            final_file,
        )
        if not final_is_valid:
            print("Warning: Labeled final output failed validation.")
            print(f"Reason: {final_validation_reason}")
            print("Replacing final output with the correct unlabeled workbook.")
            replace_file_safely(
                unlabeled_file,
                final_file,
                retries=12,
                delay=0.5,
            )

        final_is_valid, final_validation_reason = validate_output_matches_source(
            unlabeled_file,
            final_file,
        )
        if not final_is_valid:
            raise ValueError(
                f"Final output validation failed: {final_validation_reason}"
            )

        safe_delete_file(labeled_temp_file, retries=5, delay=0.3)
        safe_delete_file(unlabeled_file, retries=5, delay=0.3)
        return

    print(f"Warning: Could not apply sensitivity label to: {final_file}")
    print(f"Reason: {label_error}")
    print("Saving output without sensitivity label instead.")

    # COM has already been closed here, so fallback cannot race Excel's lock.
    replace_file_safely(
        unlabeled_file,
        final_file,
        retries=12,
        delay=0.5,
    )

    final_is_valid, final_validation_reason = validate_output_matches_source(
        unlabeled_file,
        final_file,
    )
    if not final_is_valid:
        raise ValueError(
            f"Unlabeled fallback validation failed: {final_validation_reason}"
        )

    safe_delete_file(labeled_temp_file, retries=5, delay=0.3)
    safe_delete_file(unlabeled_file, retries=5, delay=0.3)

def write_output_excel(output_file, output_df, wrap_columns=None):
    output_file = Path(output_file)

    # Special OneDrive/SharePoint workaround for LX03 only.
    # Do NOT create or keep LX03_final.xlsx because this name/file gets stuck with
    # Excel Upload Blocked / sensitivity label errors in OneDrive.
    # Instead:
    # 1. create the workbook outside Output in the local temp folder
    # 2. apply the sensitivity label to LX03_final_fixed.xlsx
    # 3. delete the old LX03_final.xlsx cloud copy if possible
    # centralization.py should read LX03_final_fixed.xlsx instead of LX03_final.xlsx.
    if output_file.name.lower() == "lx03_final.xlsx":
        TEMP_EXCEL_FOLDER.mkdir(exist_ok=True)

        local_lx03_unlabeled_file = TEMP_EXCEL_FOLDER / "LX03_final_fixed_unlabeled_temp.xlsx"
        fixed_output_file = output_file.with_name("LX03_final_fixed.xlsx")

        if local_lx03_unlabeled_file.exists():
            safe_delete_file(local_lx03_unlabeled_file, retries=5, delay=0.5)

        if fixed_output_file.exists():
            safe_delete_file(fixed_output_file, retries=5, delay=0.5)

        with pd.ExcelWriter(local_lx03_unlabeled_file, engine="xlsxwriter") as writer:
            output_df.to_excel(writer, sheet_name="Sheet1", index=False)

            workbook = writer.book
            worksheet = writer.sheets["Sheet1"]

            format_excel_sheet(
                workbook,
                worksheet,
                output_df,
                wrap_columns=wrap_columns
            )

        save_with_sensitivity_label_from_template(
            local_lx03_unlabeled_file,
            fixed_output_file,
            SENSITIVITY_TEMPLATE
        )

        safe_delete_file(local_lx03_unlabeled_file, retries=5, delay=0.5)

        if output_file.exists():
            if safe_delete_file(output_file, retries=8, delay=0.75):
                print("Deleted old LX03_final.xlsx cloud copy.")
            else:
                print("Warning: Could not delete old LX03_final.xlsx.")
                print("Close it in Excel/OneDrive, then delete it manually if needed.")

        print(f"Saved LX03 using fixed-name workaround with sensitivity label: {fixed_output_file}")
        return

    temporary_unlabeled_file = get_temporary_unlabeled_file(output_file)

    with pd.ExcelWriter(temporary_unlabeled_file, engine="xlsxwriter") as writer:
        output_df.to_excel(writer, sheet_name="Sheet1", index=False)

        workbook = writer.book
        worksheet = writer.sheets["Sheet1"]

        format_excel_sheet(
            workbook,
            worksheet,
            output_df,
            wrap_columns=wrap_columns
        )

    save_with_sensitivity_label_from_template(
        temporary_unlabeled_file,
        output_file,
        SENSITIVITY_TEMPLATE
    )


def join_values_in_original_order(values):
    cleaned_values = [
        str(value).strip()
        for value in values
    ]

    return "\n".join(cleaned_values)


def join_unique_values(values):
    seen = set()
    result = []

    for value in values:
        text = str(value).strip()

        if text == "" or text.lower() == "nan":
            continue

        key = text.upper()

        if key not in seen:
            seen.add(key)
            result.append(text)

    return "\n".join(result)


def process_md07_updated(input_file, output_file):
    df = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=str,
        engine="openpyxl"
    ).fillna("")

    # Correct MD07 column mapping:
    # C = Material / Connector SAP
    # D = Description / Connector Description
    # R = Plnt stock / Stock
    output_df = df.iloc[:, [
        2,   # C - Material
        3,   # D - Description
        17,  # R - Plnt stock
    ]].copy()

    # Decide stock column name based on output file name
    output_file_name = str(output_file).lower()

    if "md07 mexico_final.xlsx" in output_file_name:
        stock_column_name = "Mexico stock (****)"
    elif "md07 china_final.xlsx" in output_file_name:
        stock_column_name = "China stock (****)"
    elif "md07 tunisia_final.xlsx" in output_file_name:
        stock_column_name = "Tunisia stock (****)"
    elif "md07 dpr_final.xlsx" in output_file_name:
        stock_column_name = "**** stock (****)"
    else:
        stock_column_name = "Stock"

    output_df.columns = [
        "Connector SAP",
        "Connector Description",
        stock_column_name,
    ]

    for column in output_df.columns:
        output_df[column] = output_df[column].astype(str).str.strip()

    # Keep only connector-related rows
    output_df = output_df[
        output_df["Connector Description"]
        .astype(str)
        .str.strip()
        .str.upper()
        .str.startswith(("****", "****", "****", "****"))
    ].copy()

    # No grouping.
    # One MD07 input row remains one output row after filtering.
    output_df = output_df[
        [
            "Connector SAP",
            "Connector Description",
            stock_column_name,
        ]
    ].reset_index(drop=True)

    write_output_excel(
        output_file,
        output_df,
        wrap_columns=[
            "Connector Description",
        ]
    )


def process_pkt_updated_incomplete(input_file, output_file):
    df = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=str,
        engine="openpyxl"
    ).fillna("")

    # Keep and reorder only the needed PKT columns.
    output_df = df[
        [
            "ID",
            "Priority",
            "Status Description",
            "Article Number",
            "Request Date",
            "Status Date",
            "Qty",
            "Relocation Plant",
            "Receiving Plant",
            "Recipient",
            "Purpose",
            "Remark",
        ]
    ].copy()

    output_df.columns = [
        "PKT ID",
        "PKT Priority",
        "PKT Status",
        "PKT Component",
        "PKT Request Date",
        "PKT Status Date",
        "PKT Quantity",
        "PKT Reloc. Plant",
        "PKT Receiving Plant",
        "PKT Recipient",
        "PKT Purpose",
        "PKT Remark",
    ]

    # Clean spaces and hidden line breaks in all columns
    for column in output_df.columns:
        output_df[column] = (
            output_df[column]
            .astype(str)
            .str.replace("\r", "", regex=False)
            .str.replace("\n", "", regex=False)
            .str.strip()
        )

    # Keep only the required recipients
    allowed_recipients = {
        "****",
        "****",
        "****",
    }

    output_df = output_df[
        output_df["PKT Recipient"].isin(allowed_recipients)
    ].copy()

    # Format date columns as dd.mm.yyyy
    for date_column in ["PKT Request Date", "PKT Status Date"]:
        original_values = output_df[date_column].astype(str)

        parsed_dates = pd.to_datetime(
            original_values,
            errors="coerce",
            dayfirst=True
        )

        output_df[date_column] = parsed_dates.dt.strftime("%d.%m.%Y").fillna(
            original_values
                .str.replace("\r", "", regex=False)
                .str.replace("\n", "", regex=False)
                .str.strip()
        )

    def extract_9_digit_numbers(value):
        text = str(value)

        # Extract only standalone 9-digit numbers
        numbers = re.findall(r"\b\d{9}\b", text)

        # Keep unique numbers in original order
        seen = set()
        result = []

        for number in numbers:
            if number not in seen:
                seen.add(number)
                result.append(number)

        return "\n".join(result)

    # Keep only 9-digit numbers from PKT Purpose
    # Example:
    # "**** Please send..." becomes "****"
    output_df["PKT Purpose"] = output_df["PKT Purpose"].apply(
        extract_9_digit_numbers
    )

    # Final column order
    output_df = output_df[
        [
            "PKT ID",
            "PKT Priority",
            "PKT Status",
            "PKT Component",
            "PKT Request Date",
            "PKT Status Date",
            "PKT Quantity",
            "PKT Reloc. Plant",
            "PKT Receiving Plant",
            "PKT Recipient",
            "PKT Purpose",
            "PKT Remark",
        ]
    ].reset_index(drop=True)

    write_output_excel(
        output_file,
        output_df,
        wrap_columns=[
            "PKT Recipient",
            "PKT Purpose",
            "PKT Remark",
        ]
    )


def process_workflow_zita_style_updated(input_file, output_file):
    """Transform Workflow Zita exports and extract the numeric AWF workflow ID."""
    df = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=str,
        engine="openpyxl"
    ).fillna("")
    df.columns = [re.sub(r"\s+", " ", str(column)).strip() for column in df.columns]

    # The report layout changed. The current export uses Name/Job Name/etc.,
    # while an older layout used Object/Initiator/Group ID/Date Modified.
    aliases = {
        "task_name": ["Name", "Object"],
        "workflow_text": ["Job Name", "Object"],
        "parent_name": ["Parent Name", "Group ID"],
        "responsible_party": ["Responsible Party", "Initiator"],
        "task_state": ["Task State"],
        "task_type": ["Type"],
        "date_modified": ["Date Modified"],
    }

    resolved = {
        target: next((column for column in options if column in df.columns), None)
        for target, options in aliases.items()
    }

    required_targets = ["task_name", "workflow_text", "task_state", "task_type"]
    missing = [target for target in required_targets if resolved[target] is None]
    if missing:
        expected = {target: aliases[target] for target in missing}
        raise ValueError(
            "Workflow Zita Style does not match a supported layout. "
            f"Missing fields/aliases: {expected}. "
            f"Available columns: {list(df.columns)}"
        )

    def series_for(target):
        column = resolved.get(target)
        if column is None:
            return pd.Series("", index=df.index, dtype=str)
        return df[column].astype(str).str.strip()

    translation_map = {
        "Adapter Workflow starten": "Start workflow",
        "Auf Musterteile warten": "Wait for sample parts",
        "Lastenheft erstellen": "Create LH",
        "Lastenheft erstellen und einchecken": "Create & Check LH",
        "Lastenheft überarbeiten": "Revise LH",
        "Technische Doku prüfen": "Check technical documentation",
    }

    task_name = series_for("task_name")
    workflow_text = series_for("workflow_text")

    # Current Job Name example:
    # 10.1#3 (P) Testadapter Workflow: ****-001/G0611070_B0021003
    # Capture the 9-digit AWF ID before an optional revision suffix.
    workflow_id = workflow_text.str.extract(
        r"\b((?:10|11)\d{7})(?=(?:-\d{3}|/|\b))",
        expand=False,
    ).fillna("")

    output_df = pd.DataFrame({
        "PLM Status": task_name.map(lambda value: translation_map.get(value, value)),
        "Workflow": workflow_id,
        "Task State": series_for("task_state"),
        "Task Type": series_for("task_type"),
        "Parent Name": series_for("parent_name"),
        "Responsible Party": series_for("responsible_party"),
        "Date Modified": series_for("date_modified"),
    })

    output_df = output_df[
        output_df["PLM Status"].astype(str).str.strip().ne("")
    ].reset_index(drop=True)

    if output_df.empty:
        raise ValueError("Workflow Zita transformation produced zero rows")

    populated_workflows = int(output_df["Workflow"].astype(str).str.strip().ne("").sum())
    if populated_workflows == 0:
        raise ValueError(
            "Workflow Zita transformation found no numeric workflow IDs in "
            f"column '{resolved['workflow_text']}'"
        )

    print(
        f"Workflow Zita rows: {len(output_df)}; "
        f"numeric workflow IDs extracted: {populated_workflows}"
    )

    write_output_excel(
        output_file,
        output_df,
        wrap_columns=[
            "PLM Status",
            "Parent Name",
            "Responsible Party",
        ],
    )

def process_cl30n_updated(input_file, output_file):
    df = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=str,
        engine="openpyxl"
    ).fillna("")

    housing_cols = df.columns[2:22]
    contact_cols = df.columns[22:26]

    def parse_multiplier(value):
        text = str(value).strip()

        if text == "":
            return 0, ""

        match = re.match(r"^(\d+)\s*[xX]\s*(.+)$", text)

        if match:
            count = int(match.group(1))
            material = match.group(2).strip()
            return count, material

        return 1, text

    def compress_duplicates(values):
        totals = {}

        for value in values:
            count, material = parse_multiplier(value)

            if count == 0 or material == "":
                continue

            if material not in totals:
                totals[material] = 0

            totals[material] += count

        output_values = []

        for material in sorted(totals.keys(), key=lambda item: item.upper()):
            count = totals[material]

            if count > 1:
                output_values.append(f"{count}X{material}")
            else:
                output_values.append(material)

        total_count = sum(totals.values())

        return "\n".join(output_values), total_count

    def process_components(row, connector_description):
        connector_description = str(connector_description).strip().upper()
        raw_values = [str(value).strip() for value in row if str(value).strip() != ""]

        if connector_description.startswith(("****", "****")):
            expanded_values = []

            for value in raw_values:
                count, material = parse_multiplier(value)

                if count == 0 or material == "":
                    continue

                expanded_values.extend([material] * count)

            expanded_values = sorted(expanded_values, key=lambda item: item.upper())
            return "\n".join(expanded_values), len(expanded_values)

        return compress_duplicates(raw_values)

    def process_wires_others(row):
        raw_values = [str(value).strip() for value in row if str(value).strip() != ""]
        compressed_text, _ = compress_duplicates(raw_values)
        return compressed_text

    component_results = df.apply(
        lambda row: process_components(
            row[housing_cols],
            row.iloc[1]
        ),
        axis=1
    )

    components = component_results.apply(lambda result: result[0])
    component_counts = component_results.apply(lambda result: result[1])
    wires_others = df[contact_cols].apply(process_wires_others, axis=1)

    output_df = pd.DataFrame({
        "Connector SAP": df.iloc[:, 0].astype(str).str.strip(),
        "Connector Description": df.iloc[:, 1].astype(str).str.strip(),
        "Components": components,
        "No. of Components": component_counts,
        "Wires/Others": wires_others,
    })

    write_output_excel(
        output_file,
        output_df,
        wrap_columns=[
            "Connector Description",
            "Components",
            "Wires/Others"
        ]
    )


def process_lx03_updated(input_file, output_file):
    keywords = ["****", "****", "****", "****"]

    df = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=str,
        engine="openpyxl"
    ).fillna("")

    # Keep only original columns:
    # B = **** location
    # C = Connector SAP
    # J = Connector Description
    output_df = df.iloc[:, [
        1,  # B - **** location
        2,  # C - Connector SAP
        9,  # J - Connector Description
    ]].copy()

    output_df.columns = [
        "**** location",
        "Connector SAP",
        "Connector Description",
    ]

    # Clean spaces
    for column in output_df.columns:
        output_df[column] = output_df[column].astype(str).str.strip()

    # Keep only connector-related rows.
    # This keeps rows where Connector Description contains ****, ****, ****, or ****.
    pattern = "|".join(keywords)

    output_df = output_df[
        output_df["Connector Description"]
        .astype(str)
        .str.contains(pattern, case=False, na=False, regex=True)
    ].copy()

    # No grouping here.
    # If the same Connector SAP appears in multiple warehouse locations,
    # every location remains as its own row.
    output_df["_sort_connector_sap"] = pd.to_numeric(
        output_df["Connector SAP"],
        errors="coerce"
    )

    output_df = (
        output_df
        .sort_values(
            by=["_sort_connector_sap", "Connector SAP", "**** location"],
            ascending=[True, True, True],
            kind="stable"
        )
        .drop(columns=["_sort_connector_sap"])
        .reset_index(drop=True)
    )

    output_df = output_df[
        [
            "**** location",
            "Connector SAP",
            "Connector Description",
        ]
    ]

    write_output_excel(
        output_file,
        output_df,
        wrap_columns=[
            "**** location",
            "Connector Description",
        ]
    )


def process_zo012_updated_incomplete(input_file, output_file):
    df = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=str,
        engine="openpyxl"
    ).fillna("")

    # Keep original columns:
    # A  = SD Document
    # J  = Created On
    # M  = Name 1 / FOR Plant
    # P  = Purchase order no.
    # R  = Purchase Order Date
    # W  = Name / Requester
    # U  = Customer Material / Connector SAP
    # AB = Description / Connector Description
    # AN = Quantity ord. / Connector Quantity
    output_df = df.iloc[:, [
        0,   # A  - SD Document
        9,   # J  - Created On
        12,  # M  - Name 1
        15,  # P  - Purchase order no.
        17,  # R  - Purchase Order Date
        22,  # W  - Name
        20,  # U  - Customer Material
        27,  # AB - Description
        39,  # AN - Quantity ord.
    ]].copy()

    output_df.columns = [
        "Sales Doc.",
        "SD Date",
        "FOR Plant",
        "PO No.",
        "PO Date",
        "Requester",
        "Connector SAP",
        "Connector Description",
        "Connector Quantity",
    ]

    # Clean spaces
    for column in output_df.columns:
        output_df[column] = output_df[column].astype(str).str.strip()

    # Format dates as dd.mm.yyyy
    for date_column in ["SD Date", "PO Date"]:
        output_df[date_column] = pd.to_datetime(
            output_df[date_column],
            errors="coerce"
        ).dt.strftime("%d.%m.%Y").fillna(
            output_df[date_column].astype(str)
        )

    # Clean requester from e-mail format
    output_df["Requester"] = (
        output_df["Requester"]
        .astype(str)
        .str.split("@")
        .str[0]
        .str.replace(".", " ", regex=False)
        .str.strip()
    )

    def normalize_plant_name(value):
        text = str(value).strip()
        normalized_text = " ".join(text.split()).lower()

        if "****" in normalized_text:
            return "China (****)"

        if "****" in normalized_text:
            return "Tunisia (****)"

        if "****" in normalized_text:
            return "Mexico (****)"

        if "****" in normalized_text:
            return "**** (****)"

        if "****" in normalized_text:
            return "**** (****)"

        if "****" in normalized_text:
            return "**** (****)"

        if "****" in normalized_text:
            return "****"

        return text

    output_df["FOR Plant"] = output_df["FOR Plant"].apply(normalize_plant_name)

    # Keep only connector-related rows
    output_df = output_df[
        output_df["Connector Description"]
        .astype(str)
        .str.strip()
        .str.upper()
        .str.startswith(("****", "****", "****", "****"))
    ].copy()

    # No grouping.
    # One original ZO012 connector row remains one output row.
    # No Total Connector Quantity column.
    output_df = output_df[
        [
            "Sales Doc.",
            "SD Date",
            "FOR Plant",
            "PO No.",
            "PO Date",
            "Requester",
            "Connector SAP",
            "Connector Description",
            "Connector Quantity",
        ]
    ].reset_index(drop=True)

    write_output_excel(
        output_file,
        output_df,
        wrap_columns=[
            "FOR Plant",
            "Requester",
            "Connector Description",
        ]
    )
    df = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=str,
        engine="openpyxl"
    ).fillna("")

    # Keep original columns:
    # A  = SD Document
    # J  = Created On
    # M  = Name 1 / FOR Plant
    # P  = Purchase order no.
    # R  = Purchase Order Date
    # W  = Name / Requester
    # U  = Customer Material / Connector SAP
    # AB = Description.3 / Connector Description
    # AN = Quantity ord. / Connector Quantity
    output_df = df.iloc[:, [
        0,   # A  - SD Document
        9,   # J  - Created On
        12,  # M  - Name 1
        15,  # P  - Purchase order no.
        17,  # R  - Purchase Order Date
        22,  # W  - Name
        20,  # U  - Customer Material
        27,  # AB - Description.3
        39,  # AN - Quantity ord.
    ]].copy()

    output_df.columns = [
        "Sales Doc.",
        "SD Date",
        "FOR Plant",
        "PO No.",
        "PO Date",
        "Requester",
        "Connector SAP",
        "Connector Description",
        "Connector Quantity",
    ]

    # Format date columns as dd.mm.yyyy
    for date_column in ["SD Date", "PO Date"]:
        output_df[date_column] = pd.to_datetime(
            output_df[date_column],
            errors="coerce"
        ).dt.strftime("%d.%m.%Y").fillna(
            output_df[date_column].astype(str)
        )

    # Clean requester from e-mail style values
    output_df["Requester"] = (
        output_df["Requester"]
        .astype(str)
        .str.split("@")
        .str[0]
        .str.replace(".", " ", regex=False)
        .str.strip()
    )

    def normalize_plant_name(value):
        text = str(value).strip()
        normalized_text = " ".join(text.split()).lower()

        if "****" in normalized_text:
            return "China (****)"

        if "****" in normalized_text:
            return "Tunisia (****)"

        if "****" in normalized_text:
            return "Mexico (****)"

        if "****" in normalized_text:
            return "**** (****)"

        if "****" in normalized_text:
            return "**** (****)"

        if "****" in normalized_text:
            return "****"

        return text

    output_df["FOR Plant"] = output_df["FOR Plant"].apply(normalize_plant_name)

    # Keep only connector-related rows
    output_df = output_df[
        output_df["Connector Description"]
        .astype(str)
        .str.strip()
        .str.upper()
        .str.startswith(("****", "****", "****", "****"))
    ].copy()

    # No grouping.
    # If the same Connector SAP appears in multiple Sales Docs / POs,
    # every original row remains separate.
    output_df = output_df[
        [
            "Sales Doc.",
            "SD Date",
            "FOR Plant",
            "PO No.",
            "PO Date",
            "Requester",
            "Connector SAP",
            "Connector Description",
            "Connector Quantity",
        ]
    ].reset_index(drop=True)

    write_output_excel(
        output_file,
        output_df,
        wrap_columns=[
            "FOR Plant",
            "Requester",
            "Connector Description",
        ]
    )


def process_zqme001_updated_incomplete(input_file, output_file):
    df = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=str,
        engine="openpyxl"
    ).fillna("")

    # Keep original columns:
    # A  = Pur. Doc.
    # D  = Doc. Date
    # H  = Plnt
    # I  = Material
    # M  = Name 1 / Vendor
    # P  = PO Quantity
    # U  = Created By
    # AV = Acknowledgment / Sales Doc.
    # AW = Info rec.
    # BP = Purch.Req.
    # J  = Short Text
    output_df = df.iloc[:, [
        0,   # A  - Pur. Doc.
        3,   # D  - Doc. Date
        7,   # H  - Plnt
        8,   # I  - Material
        12,  # M  - Name 1 / Vendor
        15,  # P  - PO Quantity
        20,  # U  - Created By
        47,  # AV - Acknowledgment / Sales Doc.
        48,  # AW - Info rec.
        67,  # BP - Purch.Req.
        9,   # J  - Short Text
    ]].copy()

    output_df.columns = [
        "PO No.",
        "PO Date",
        "FOR Plant",
        "Connector SAP",
        "Vendor",
        "Connector Quantity",
        "Requester",
        "Sales Doc.",
        "Info rec.",
        "Purch.Req.",
        "Connector Description",
    ]

    # Format PO Date as dd.mm.yyyy
    output_df["PO Date"] = pd.to_datetime(
        output_df["PO Date"],
        errors="coerce"
    ).dt.strftime("%d.%m.%Y").fillna(
        output_df["PO Date"].astype(str)
    )

    def normalize_vendor_name(value):
        text = str(value).strip()
        normalized_text = " ".join(text.split()).lower()

        if "****" in normalized_text:
            return "China (****)"

        if "****" in normalized_text:
            return "Tunisia (****)"

        if "****" in normalized_text:
            return "Mexico (****)"

        if "****" in normalized_text:
            return "**** (****)"

        if "****" in normalized_text:
            return "**** (****)"

        if "****" in normalized_text:
            return "**** (****)"

        if "****" in normalized_text:
            return "****"

        return text

    output_df["Vendor"] = output_df["Vendor"].apply(normalize_vendor_name)

    requester_map = {
        "****": "****",
        "****": "****",
        "****": "****",
        "****": "****",
        "****": "****",
    }

    output_df["Requester"] = (
        output_df["Requester"]
        .astype(str)
        .str.strip()
        .apply(lambda value: requester_map.get(value.upper(), value))
    )

    # Remove leading 00 from Sales Doc.
    output_df["Sales Doc."] = (
        output_df["Sales Doc."]
        .astype(str)
        .str.strip()
        .str.replace(r"^00", "", regex=True)
    )

    # Keep only connector-related rows
    output_df = output_df[
        output_df["Connector Description"]
        .astype(str)
        .str.strip()
        .str.upper()
        .str.startswith(("****", "****", "****", "****"))
    ].copy()

    # No grouping.
    # If the same Connector SAP appears in multiple PO / Purch.Req. / Sales Doc. lines,
    # every original row remains separate.
    output_df = output_df[
        [
            "PO No.",
            "PO Date",
            "FOR Plant",
            "Connector SAP",
            "Vendor",
            "Connector Quantity",
            "Requester",
            "Sales Doc.",
            "Info rec.",
            "Purch.Req.",
            "Connector Description",
        ]
    ].reset_index(drop=True)

    write_output_excel(
        output_file,
        output_df,
        wrap_columns=[
            "FOR Plant",
            "Vendor",
            "Requester",
            "Connector Description",
        ]
    )


def process_coois_connector_updated(input_file, output_file):
    df = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=str,
        engine="openpyxl"
    ).fillna("")

    output_df = df.iloc[:, [
        0,
        1,
        3,
        4,
        7,
    ]].copy()

    output_df.columns = [
        "Planned Order No.",
        "Connector SAP",
        "PA Requirement Date",
        "PA Requirement Quantity",
        "Connector Description",
    ]

    output_df["PA Requirement Date"] = pd.to_datetime(
    output_df["PA Requirement Date"],
    errors="coerce"
).dt.strftime("%d.%m.%Y").fillna(
    output_df["PA Requirement Date"].astype(str)
)

    write_output_excel(
        output_file,
        output_df,
        wrap_columns=[
            "Connector Description"
        ]
    )

def process_coois_pa_bpa_ma_ka_updated(input_file, output_file):
    df = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=str,
        engine="openpyxl"
    ).fillna("")

    # Keep only original columns:
    # A = Material Number
    # B = Order
    # E = Material description
    # H = Order quantity (GMEIN)
    output_df = df.iloc[:, [
        0,  # A - Material Number
        1,  # B - Order
        4,  # E - Material description
        7,  # H - Order quantity (GMEIN)
    ]].copy()

    output_df.columns = [
        "PA/BPA/MA/KA SAP",
        "Planned Order No.",
        "PA/BPA/MA/KA Description",
        "PA/BPA/MA/KA Req. Quantity",
    ]

    # Sort Planned Order No. from lowest to highest
    output_df["_sort_planned_order_no"] = pd.to_numeric(
        output_df["Planned Order No."],
        errors="coerce"
    )

    output_df = (
        output_df
        .sort_values(
            by=["_sort_planned_order_no", "Planned Order No."],
            ascending=[True, True],
            kind="stable"
        )
        .drop(columns=["_sort_planned_order_no"])
        .reset_index(drop=True)
    )

    write_output_excel(
        output_file,
        output_df,
        wrap_columns=[
            "PA/BPA/MA/KA Description"
        ]
    )

def process_raport_awf_jovic_updated(input_file, output_file):
    """
    Transform the current tabular Raport AWF Jovic export.

    The current source already contains one AWF record per Excel row. The
    function reads the named columns directly instead of rebuilding
    semicolon-delimited logical records.

    SAP numbers are extracted from the SAP-related source columns and are
    classified as PMO, PMM, PMK, or PMV through CL30N.
    """
    input_file = Path(input_file)
    output_file = Path(output_file)

    id_pattern = re.compile(r"^\d{9}$")
    sap_pattern = re.compile(
        r"(?<!\d)(50\d{7})(?:\s*/\s*blocked|\s*-\s*blocked)?(?!\d)",
        re.IGNORECASE,
    )
    pm_type_pattern = re.compile(
        r"^(****|****|****|****)(?:\b|[_\-\s])",
        re.IGNORECASE,
    )

    def clean_value(value):
        if value is None or pd.isna(value):
            return ""
        text = str(value).replace("\r\n", "\n").replace("\r", "\n").strip()
        if text.endswith(".0"):
            numeric_part = text[:-2]
            if numeric_part.isdigit():
                return numeric_part
        return text

    def normalize_header(value):
        return re.sub(r"\s+", " ", clean_value(value)).strip()

    def normalize_date(value):
        if value is None or pd.isna(value) or clean_value(value) == "":
            return ""
        parsed = pd.to_datetime(value, errors="coerce", dayfirst=True)
        if pd.isna(parsed):
            return clean_value(value)
        return parsed.strftime("%d.%m.%Y")

    def extract_sap_numbers(values):
        result = []
        seen = set()
        for value in values:
            for match in sap_pattern.finditer(clean_value(value)):
                sap = match.group(1)
                if sap not in seen:
                    seen.add(sap)
                    result.append(sap)
        return result

    def find_cl30n_file():
        """Find the first available CL30N source beside the AWF workbook."""
        base_folder = input_file.parent
        candidates = [
            base_folder / "CL30N_updated.xlsx",
            base_folder / "Connector_Centralized.xlsx",
            base_folder / "Output" / "CL30N_final.xlsx",
            base_folder / "Output" / "Connector_Centralized.xlsx",
        ]
        for candidate in candidates:
            if candidate.exists():
                return candidate
        raise FileNotFoundError(
            "Could not find CL30N source file. Expected one of: "
            "CL30N_updated.xlsx, Connector_Centralized.xlsx, "
            "Output/CL30N_final.xlsx, or Output/Connector_Centralized.xlsx"
        )

    def load_cl30n_mapping(cl30n_file):
        """
        Create SAP -> PM type mapping from either supported CL30N layout:
        - Connector SAP / Connector Description
        - Object / Description
        """
        workbook = load_workbook(cl30n_file, read_only=True, data_only=True)
        try:
            if "03_CL30N_Master" in workbook.sheetnames:
                worksheet = workbook["03_CL30N_Master"]
            else:
                worksheet = workbook.active

            header_row = next(
                worksheet.iter_rows(min_row=1, max_row=1, values_only=True)
            )
            headers = [normalize_header(header) for header in header_row]

            sap_column_name = next(
                (name for name in ("Connector SAP", "Object") if name in headers),
                None,
            )
            description_column_name = next(
                (
                    name
                    for name in ("Connector Description", "Description")
                    if name in headers
                ),
                None,
            )

            if sap_column_name is None or description_column_name is None:
                raise ValueError(
                    "CL30N is missing the SAP or description column. Expected "
                    "Connector SAP/Object and Connector Description/Description. "
                    f"Found headers: {headers}"
                )

            sap_index = headers.index(sap_column_name)
            description_index = headers.index(description_column_name)
            mapping = {}

            for row in worksheet.iter_rows(min_row=2, values_only=True):
                if len(row) <= max(sap_index, description_index):
                    continue
                sap = clean_value(row[sap_index])
                description = clean_value(row[description_index])
                if not re.fullmatch(r"50\d{7}", sap):
                    continue
                match = pm_type_pattern.match(description)
                mapping[sap] = match.group(1).upper() if match else ""

            print(f"Using CL30N file: {cl30n_file}")
            print(
                "Resolved CL30N columns: "
                f"SAP='{sap_column_name}', Description='{description_column_name}'"
            )
            print(f"Loaded {len(mapping)} SAP -> PM mappings from CL30N")
            return mapping
        finally:
            workbook.close()

    dataframe = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=object,
        engine="openpyxl",
    ).fillna("")
    dataframe.columns = [normalize_header(column) for column in dataframe.columns]

    required_columns = [
        "ID",
        "Name",
        "Workflow_created_start",
        "Workflow_created_finish",
        "Sample_part_procurement_start",
        "Sample_Parts_received",
    ]
    missing_columns = [
        column for column in required_columns if column not in dataframe.columns
    ]
    if missing_columns:
        raise ValueError(
            f"{input_file.name} is missing required columns: {missing_columns}. "
            f"Available columns: {list(dataframe.columns)}"
        )

    sap_source_columns = [
        column
        for column in (
            "SAP-Nr.",
            "SAP-Nr. ****",
            "SAP-Nr. ****",
            "SAP-Nr. ****",
            "SAP-nr. ****",
            "SAP-No. ****",
            "SAP_No_Teststation",
        )
        if column in dataframe.columns
    ]
    if not sap_source_columns:
        raise ValueError(
            f"{input_file.name} contains no supported SAP number columns"
        )

    cl30n_mapping = load_cl30n_mapping(find_cl30n_file())
    output_rows = []

    for _, source_row in dataframe.iterrows():
        record_id = clean_value(source_row["ID"])
        if not id_pattern.fullmatch(record_id):
            continue

        buckets = {"****": [], "****": [], "****": [], "****": []}
        sap_values = [source_row[column] for column in sap_source_columns]

        for sap in extract_sap_numbers(sap_values):
            sap_type = cl30n_mapping.get(sap, "")
            if sap_type in buckets and sap not in buckets[sap_type]:
                buckets[sap_type].append(sap)

        output_rows.append(
            {
                "ID": record_id,
                "Name": clean_value(source_row["Name"]),
                "SAP-Nr. ****": "\n".join(buckets["****"]),
                "SAP-Nr. ****": "\n".join(buckets["****"]),
                "SAP-Nr. ****": "\n".join(buckets["****"]),
                "SAP-nr. ****": "\n".join(buckets["****"]),
                "Workflow_created_start": normalize_date(
                    source_row["Workflow_created_start"]
                ),
                "Workflow_created_finish": normalize_date(
                    source_row["Workflow_created_finish"]
                ),
                "Sample_part_procurement_start": normalize_date(
                    source_row["Sample_part_procurement_start"]
                ),
                "Sample_Parts_received": normalize_date(
                    source_row["Sample_Parts_received"]
                ),
            }
        )

    output_columns = [
        "ID",
        "Name",
        "SAP-Nr. ****",
        "SAP-Nr. ****",
        "SAP-Nr. ****",
        "SAP-nr. ****",
        "Workflow_created_start",
        "Workflow_created_finish",
        "Sample_part_procurement_start",
        "Sample_Parts_received",
    ]
    output_df = pd.DataFrame(output_rows, columns=output_columns)

    if output_df.empty:
        raise ValueError(
            "Raport AWF Jovic transformation produced zero valid 9-digit ID rows"
        )

    populated_sap_rows = int(
        output_df[["SAP-Nr. ****", "SAP-Nr. ****", "SAP-Nr. ****", "SAP-nr. ****"]]
        .astype(str)
        .apply(lambda row: any(value.strip() for value in row), axis=1)
        .sum()
    )
    print(
        f"AWF source rows: {len(dataframe)}; output rows: {len(output_df)}; "
        f"rows with classified SAP numbers: {populated_sap_rows}"
    )

    write_output_excel(
        output_file,
        output_df,
        wrap_columns=[
            "SAP-Nr. ****",
            "SAP-Nr. ****",
            "SAP-Nr. ****",
            "SAP-nr. ****",
        ],
    )

def process_open_orders_with_new_design_updated(input_file, output_file):
    """
    Processes Open Orders with New Design_updated.xlsx.

    Output columns:
    - Date
    - Client Company
    - Client person name
    - SAP MA KA No.
    - MA KA Description
    - Mapa incompleta
    - Other Departments' Remarks
    - Connector SAP
    - Connector Status

    Rules:
    - Keep only rows where MA KA Description contains MA or KA.
    - Rows where Mapa incompleta is populated are bolded.
    """

    input_file = Path(input_file)
    output_file = Path(output_file)

    df = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=str,
        engine="openpyxl"
    ).fillna("")

    # Clean column names to avoid issues with accidental spaces.
    df.columns = [str(column).strip() for column in df.columns]

    required_columns = [
        "Date introduced",
        "Client",
        "SAP NO",
        "Description",
        "Mapa incompleta",
        "Remarks",
    ]

    missing_columns = [
        column for column in required_columns
        if column not in df.columns
    ]

    if missing_columns:
        raise ValueError(
            f"Open Orders with New Design is missing columns: {missing_columns}"
        )

    output_df = pd.DataFrame(
        {
            "Date": df["Date introduced"],
            "Client Company": df["Client"],
            "Client person name": "",
            "SAP MA KA No.": df["SAP NO"],
            "MA KA Description": df["Description"],
            "Mapa incompleta": df["Mapa incompleta"],
            "Other Departments' Remarks": df["Remarks"],
            "Connector SAP": "",
            "Connector Status": "",
        }
    )

    # Keep only rows where MA KA Description contains MA or KA.
    output_df = output_df[
        output_df["MA KA Description"]
        .astype(str)
        .str.contains(
            r"(?i)\b(?:MA|KA)\b|^(?:MA|KA)",
            regex=True,
            na=False
        )
    ].copy()

    # Convert Date to real Excel date values.
    output_df["Date"] = pd.to_datetime(
        output_df["Date"],
        errors="coerce"
    )

    # Rows where Mapa incompleta is populated should be bold.
    mapa_bold_mask = (
        output_df["Mapa incompleta"]
        .astype(str)
        .str.strip()
        .ne("")
    )

    temporary_unlabeled_file = get_temporary_unlabeled_file(output_file)

    with pd.ExcelWriter(
        temporary_unlabeled_file,
        engine="xlsxwriter",
        date_format="dd.mm.yyyy",
        datetime_format="dd.mm.yyyy"
    ) as writer:
        output_df.to_excel(writer, sheet_name="Sheet1", index=False)

        workbook = writer.book
        worksheet = writer.sheets["Sheet1"]

        format_excel_sheet(
            workbook,
            worksheet,
            output_df,
            wrap_columns=[
                "MA KA Description",
                "Mapa incompleta",
                "Other Departments' Remarks",
            ]
        )

        bold_row_format = workbook.add_format(
            {
                "bold": True,
                "text_wrap": True,
                "valign": "top",
            }
        )

        # Excel row 0 is header. Data starts from row 1.
        for excel_row_index, should_be_bold in enumerate(mapa_bold_mask, start=1):
            if should_be_bold:
                worksheet.set_row(excel_row_index, None, bold_row_format)

    fixed_output_file = output_file.with_name(
        "Open Orders with New Design_final_fixed.xlsx"
    )

    save_with_sensitivity_label_from_template(
        temporary_unlabeled_file,
        fixed_output_file,
        SENSITIVITY_TEMPLATE
    )

    validation_workbook = load_workbook(
        fixed_output_file,
        read_only=True,
        data_only=False,
    )
    validation_workbook.close()

    print(
        "Saved Open Orders with New Design using fixed-name workaround: "
        f"{fixed_output_file}"
    )
    return fixed_output_file


def process_carcase_receptionate_updated(input_file, output_file):
    """Transform Carcase receptionate into the agreed seven-column layout."""
    df = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=str,
        engine="openpyxl",
    ).fillna("")

    if df.shape[1] < 7:
        raise ValueError(
            "Carcase receptionate must contain at least seven columns. "
            f"Found: {df.shape[1]}"
        )

    output_df = df.iloc[:, 0:7].copy()
    output_df.columns = [
        "Connector SAP",
        "Connector Description",
        "Connector Quantity",
        "SAP Factura",
        "Received Date",
        "Comments",
        "Part missing?",
    ]

    for column in output_df.columns:
        output_df[column] = output_df[column].astype(str).str.strip()

    parsed_dates = pd.to_datetime(
        output_df["Received Date"],
        errors="coerce",
        dayfirst=False,
    )
    output_df["Received Date"] = parsed_dates.dt.strftime(
        "%d.%m.%Y"
    ).fillna(output_df["Received Date"])

    output_df = output_df[
        output_df.apply(
            lambda row: any(str(value).strip() for value in row),
            axis=1,
        )
    ].reset_index(drop=True)

    write_output_excel(
        output_file,
        output_df,
        wrap_columns=[
            "Connector Description",
            "Comments",
            "Part missing?",
        ],
    )


def process_neincarcate_in_pkt_updated(input_file, output_file):
    """Transform Neincarcate in PKT into the agreed five-column layout."""
    df = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=str,
        engine="openpyxl",
    ).fillna("")

    if df.shape[1] < 7:
        raise ValueError(
            "Neincarcate in PKT must contain at least seven columns. "
            f"Found: {df.shape[1]}"
        )

    purpose_text = df.iloc[:, 5].astype(str).str.strip()
    connector_sap = purpose_text.str.extract(
        r"\b(\d{9})\b",
        expand=False,
    ).fillna("")

    ordering_date_raw = df.iloc[:, 6].astype(str).str.strip()
    parsed_dates = pd.to_datetime(
        ordering_date_raw,
        errors="coerce",
        dayfirst=True,
    )
    ordering_date = parsed_dates.dt.strftime(
        "%d.%m.%Y"
    ).fillna(ordering_date_raw)

    output_df = pd.DataFrame(
        {
            "PKT Component": df.iloc[:, 0].astype(str).str.strip(),
            "Connector Quantity": df.iloc[:, 2].astype(str).str.strip(),
            "PKT Reloc. Plant": df.iloc[:, 3].astype(str).str.strip(),
            "Connector SAP": connector_sap,
            "Connector Ordering Date": ordering_date,
        }
    )

    output_df = output_df[
        output_df.apply(
            lambda row: any(str(value).strip() for value in row),
            axis=1,
        )
    ].reset_index(drop=True)

    write_output_excel(
        output_file,
        output_df,
        wrap_columns=["PKT Reloc. Plant"],
    )



def process_comenzi_pmk_pmv_updated(input_file, output_file):
    """Transform Comenzi **** **** into a three-column dated output."""
    df = pd.read_excel(
        input_file,
        sheet_name=0,
        dtype=str,
        engine="openpyxl",
    ).fillna("")

    if df.shape[1] < 3:
        raise ValueError(
            "Comenzi **** **** must contain at least three columns. "
            f"Found: {df.shape[1]}"
        )

    output_df = df.iloc[:, 0:3].copy()
    output_df.columns = [
        "Workflow ID",
        "Connector SAP",
        "Data",
    ]

    output_df["Workflow ID"] = output_df["Workflow ID"].astype(str).str.strip()
    output_df["Connector SAP"] = output_df["Connector SAP"].astype(str).str.strip()

    parsed_dates = pd.to_datetime(
        output_df["Data"].astype(str).str.strip(),
        errors="coerce",
        dayfirst=True,
    )
    output_df["Data"] = parsed_dates.dt.strftime("%d.%m.%Y").fillna(
        output_df["Data"].astype(str).str.strip()
    )

    output_df = output_df[
        output_df.apply(
            lambda row: any(str(value).strip() for value in row),
            axis=1,
        )
    ].reset_index(drop=True)

    temporary_unlabeled_file = get_temporary_unlabeled_file(output_file)

    with pd.ExcelWriter(
        temporary_unlabeled_file,
        engine="xlsxwriter",
        date_format="dd.mm.yyyy",
        datetime_format="dd.mm.yyyy",
    ) as writer:
        output_df.to_excel(writer, sheet_name="Sheet1", index=False)
        workbook = writer.book
        worksheet = writer.sheets["Sheet1"]
        format_excel_sheet(workbook, worksheet, output_df)
        worksheet.set_column(0, 0, 16)
        worksheet.set_column(1, 1, 16)
        worksheet.set_column(2, 2, 16)

    save_with_sensitivity_label_from_template(
        temporary_unlabeled_file,
        output_file,
        SENSITIVITY_TEMPLATE,
    )
