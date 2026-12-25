# NOTICE: REDACTED PORTFOLIO COPY
# Sensitive organizational values have been replaced with "****".
# Function structure and processing order are retained; this copy is not runnable.
# Publication requires an independent confidentiality review.

from pathlib import Path
from datetime import datetime
import time
import shutil
import tempfile
import win32com.client as win32


# ============================================================
# Paths
# ============================================================

# Main folder where this script is located
folder = Path(__file__).parent

# Folder where updated files will be saved
updated_folder = folder / "Updated"
updated_folder.mkdir(exist_ok=True)

# Sensitivity label template
sensitivity_template = folder / "Training grounds" / "Sensitivity label.xlsx"

# Show Excel while testing?
SHOW_EXCEL = False

# Files intentionally skipped by this converter
SKIP_EXCEL_FILES = {
    "report_awf_incl_filter.xlsm",
}


print(f"Scanning folder: {folder}")
print(f"Saving updated files to: {updated_folder}")
print(f"Sensitivity template: {sensitivity_template}")
print(f"Template exists: {sensitivity_template.exists()}")


# ============================================================
# File detection
# ============================================================

files = [
    file for file in folder.iterdir()
    if file.is_file()
]

print(f"\nFound {len(files)} files:\n")

for file in files:
    modified_time = datetime.fromtimestamp(file.stat().st_mtime)
    formatted_time = modified_time.strftime("%d/%m/%Y")
    print(f"{file.name:<40} | Last modified: {formatted_time}")


excel_files = [
    file for file in files
    if file.suffix.lower() in [".xlsx", ".xlsm", ".xls"]
    and not file.name.startswith("~$")
    and file.name.lower() not in SKIP_EXCEL_FILES
]

csv_files = [
    file for file in files
    if file.suffix.lower() == ".csv"
    and not file.name.startswith("~$")
]

print(f"\nExcel files to process: {len(excel_files)}\n")
print(f"CSV files to process: {len(csv_files)}\n")


# ============================================================
# Helpers
# ============================================================

def get_file_start(file_path):
    with open(file_path, "rb") as file:
        return file.read(8)


def wait_for_file(file_path, seconds=10):
    for _ in range(seconds * 10):
        if file_path.exists() and file_path.stat().st_size > 0:
            return True
        time.sleep(0.1)
    return file_path.exists()


def delete_existing_output(file_path):
    if not file_path.exists():
        return True

    for attempt in range(1, 6):
        try:
            file_path.unlink()
            return True
        except PermissionError:
            print(f"Output file is locked. Retrying delete {attempt}/5: {file_path.name}")
            time.sleep(1)

    return not file_path.exists()


def validate_true_xlsx(file_path):
    if not wait_for_file(file_path, seconds=10):
        print("Updated file was not created.")
        return False

    updated_start = get_file_start(file_path)
    print(f"Updated file starts with: {updated_start}")

    if updated_start.startswith(b"PK"):
        print("SUCCESS: Updated file is a true XLSX file.")
        return True

    print("WARNING: Updated file is not a true XLSX file.")
    return False


# ============================================================
# Excel conversion
# ============================================================

def copy_first_sheet_to_updated_file(source_file, updated_file, template_file):
    excel = None
    source_workbook = None
    new_workbook = None
    template_workbook = None

    try:
        print(f"\nOpening source file: {source_file.name}")

        if not delete_existing_output(updated_file):
            print(f"Could not delete existing output file: {updated_file.name}")
            return False

        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = SHOW_EXCEL
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.AskToUpdateLinks = False

        # Open sensitivity template and keep label information if available
        label_info = None

        if template_file.exists():
            try:
                template_workbook = excel.Workbooks.Open(str(template_file.resolve()), ReadOnly=True)
                label_info = template_workbook.SensitivityLabel.GetLabel()
                print("Sensitivity label loaded from template.")
            except Exception as label_error:
                print("Could not load sensitivity label from template.")
                print(f"Label error: {label_error}")
                label_info = None
        else:
            print("Sensitivity template not found. File will be saved without label.")

        source_workbook = excel.Workbooks.Open(
            str(source_file.resolve()),
            UpdateLinks=0,
            ReadOnly=True,
            CorruptLoad=1
        )

        print("Source file opened.")
        print(f"Sheets found: {source_workbook.Worksheets.Count}")

        source_workbook.Worksheets(1).Copy()
        new_workbook = excel.ActiveWorkbook
        print("First sheet copied into a new workbook.")

        if label_info is not None:
            try:
                new_workbook.SensitivityLabel.SetLabel(label_info, label_info)
                print("Sensitivity label applied.")
            except Exception as apply_error:
                print("Could not apply sensitivity label.")
                print(f"Label apply error: {apply_error}")

        new_workbook.CheckCompatibility = False
        new_workbook.SaveAs(
            Filename=str(updated_file.resolve()),
            FileFormat=51,
            ConflictResolution=2,
            Local=True
        )

        print(f"Saved updated file: {updated_file.name}")

        new_workbook.Close(False)
        new_workbook = None

        source_workbook.Close(False)
        source_workbook = None

        if template_workbook is not None:
            template_workbook.Close(False)
            template_workbook = None

        excel.Quit()
        excel = None

        return validate_true_xlsx(updated_file)

    except Exception as error:
        print(f"Could not process file: {source_file.name}")
        print(f"Error: {error}")
        return False

    finally:
        try:
            if new_workbook is not None:
                new_workbook.Close(False)
        except:
            pass

        try:
            if source_workbook is not None:
                source_workbook.Close(False)
        except:
            pass

        try:
            if template_workbook is not None:
                template_workbook.Close(False)
        except:
            pass

        try:
            if excel is not None:
                excel.Quit()
        except:
            pass



def copy_open_orders_new_design_special(source_file, updated_file, template_file):
    """
    Special converter only for Open Orders with New Design.

    Required sheet:
        Daily business 2026

    Important:
    Do NOT scan for the largest sheet and do NOT copy UsedRange. That can pick
    old/archived data or create a malformed output. For the old XLS variant,
    copy the exact worksheet object named Daily business 2026 into a new workbook.

    If the source is already a true XLSX, copy as-is and let downstream scripts
    read the first sheet / required sheet directly.
    """
    excel = None
    source_workbook = None
    new_workbook = None
    template_workbook = None
    local_temp_xlsx = None

    try:
        print(f"\nOpening source file with Open Orders special rule: {source_file.name}")

        if not delete_existing_output(updated_file):
            print(f"Could not delete existing output file: {updated_file.name}")
            return False

        file_start = get_file_start(source_file)

        # If already a real XLSX, avoid Excel COM completely for this unstable file.
        if file_start.startswith(b"PK"):
            print("Open Orders file is already a true XLSX file.")
            print("Copying file as-is. Downstream should read the required sheet.")
            shutil.copy2(source_file, updated_file)
            print(f"Saved updated file by direct copy: {updated_file.name}")
            return validate_true_xlsx(updated_file)

        print("Open Orders file is old XLS / compound format.")
        print("Copying exact worksheet: Daily business 2026")

        local_temp_folder = Path(tempfile.gettempdir()) / "Python_Project_Excel_Temp"
        local_temp_folder.mkdir(exist_ok=True)
        local_temp_xlsx = local_temp_folder / "Open Orders with New Design_updated_temp.xlsx"

        if local_temp_xlsx.exists():
            try:
                local_temp_xlsx.unlink()
            except PermissionError:
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                local_temp_xlsx = local_temp_folder / f"Open Orders with New Design_updated_temp_{timestamp}.xlsx"

        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = SHOW_EXCEL
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.AskToUpdateLinks = False

        label_info = None
        if template_file.exists():
            try:
                template_workbook = excel.Workbooks.Open(str(template_file.resolve()), ReadOnly=True)
                label_info = template_workbook.SensitivityLabel.GetLabel()
                print("Sensitivity label loaded from template.")
            except Exception as label_error:
                print("Could not load sensitivity label from template.")
                print(f"Label error: {label_error}")
                label_info = None

        source_workbook = excel.Workbooks.Open(
            str(source_file.resolve()),
            UpdateLinks=0,
            ReadOnly=True,
            CorruptLoad=1
        )

        print("Source file opened.")
        print(f"Sheets found: {source_workbook.Worksheets.Count}")

        required_sheet_name = "daily business 2026"
        source_sheet = None

        for sheet_index in range(1, source_workbook.Worksheets.Count + 1):
            candidate_sheet = source_workbook.Worksheets(sheet_index)
            candidate_name = str(candidate_sheet.Name).strip()
            print(f"Sheet {sheet_index}: {candidate_name}")

            if candidate_name.lower() == required_sheet_name:
                source_sheet = candidate_sheet
                break

        if source_sheet is None:
            raise ValueError("Required sheet not found: Daily business 2026")

        # Make sure the sheet can be copied.
        try:
            source_sheet.Visible = -1  # xlSheetVisible
        except Exception:
            pass

        source_sheet.Copy()
        new_workbook = excel.ActiveWorkbook
        print("Daily business 2026 copied into a new workbook.")

        try:
            new_workbook.Worksheets(1).Name = "Daily business 2026"
        except Exception:
            pass

        if label_info is not None:
            try:
                new_workbook.SensitivityLabel.SetLabel(label_info, label_info)
                print("Sensitivity label applied.")
            except Exception as apply_error:
                print("Could not apply sensitivity label.")
                print(f"Label apply error: {apply_error}")

        new_workbook.CheckCompatibility = False
        new_workbook.SaveAs(
            Filename=str(local_temp_xlsx.resolve()),
            FileFormat=51,
            ConflictResolution=2,
            Local=True
        )

        print(f"Saved local temp XLSX: {local_temp_xlsx}")

        new_workbook.Close(False)
        new_workbook = None

        source_workbook.Close(False)
        source_workbook = None

        if template_workbook is not None:
            template_workbook.Close(False)
            template_workbook = None

        excel.Quit()
        excel = None

        if not validate_true_xlsx(local_temp_xlsx):
            print("Local temp XLSX was not created correctly.")
            return False

        shutil.copy2(local_temp_xlsx, updated_file)
        print(f"Copied local temp XLSX to Updated folder: {updated_file.name}")

        try:
            local_temp_xlsx.unlink()
        except Exception:
            pass

        return validate_true_xlsx(updated_file)

    except Exception as error:
        print(f"Could not process file with Open Orders special rule: {source_file.name}")
        print(f"Error: {error}")
        return False

    finally:
        try:
            if new_workbook is not None:
                new_workbook.Close(False)
        except:
            pass

        try:
            if source_workbook is not None:
                source_workbook.Close(False)
        except:
            pass

        try:
            if template_workbook is not None:
                template_workbook.Close(False)
        except:
            pass

        try:
            if excel is not None:
                excel.CutCopyMode = False
                excel.Quit()
        except:
            pass


# ============================================================
# CSV conversion using labelled template workbook
# ============================================================

def convert_csv_using_sensitivity_template(source_file, updated_file, template_file):
    """
    CSV cannot carry a sensitivity label itself.
    Therefore this function opens the sensitivity template first, imports the
    CSV data into that labelled workbook, and then saves the result as XLSX.
    """

    excel = None
    csv_workbook = None
    output_workbook = None

    try:
        print(f"\nOpening CSV file: {source_file.name}")

        if not template_file.exists():
            print("Sensitivity template is missing. CSV conversion cannot create labelled workbook.")
            print(f"Expected template: {template_file}")
            return False

        if not delete_existing_output(updated_file):
            print(f"Could not delete existing output file: {updated_file.name}")
            return False

        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = SHOW_EXCEL
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.AskToUpdateLinks = False

        # 1. Open the template first. This is the labelled workbook used as output base.
        output_workbook = excel.Workbooks.Open(str(template_file.resolve()), ReadOnly=False)
        print("Sensitivity template opened as output workbook.")

        # 2. Open CSV normally. This lets Excel decide how to display the CSV.
        csv_workbook = excel.Workbooks.Open(str(source_file.resolve()))
        print("CSV file opened in Excel.")

        source_sheet = csv_workbook.Worksheets(1)
        target_sheet = output_workbook.Worksheets(1)

        # 3. Clear template sheet and copy CSV used range into it.
        target_sheet.Cells.Clear()
        source_sheet.UsedRange.Copy(Destination=target_sheet.Range("A1"))
        print("CSV content imported into labelled workbook.")

        try:
            target_sheet.Name = source_file.stem[:31]
        except Exception:
            pass

        csv_workbook.Close(False)
        csv_workbook = None

        # 4. Save labelled workbook as true XLSX.
        output_workbook.CheckCompatibility = False
        output_workbook.SaveAs(
            Filename=str(updated_file.resolve()),
            FileFormat=51,
            ConflictResolution=2,
            Local=True
        )

        print(f"Saved updated CSV file: {updated_file.name}")

        output_workbook.Close(False)
        output_workbook = None

        excel.Quit()
        excel = None

        return validate_true_xlsx(updated_file)

    except Exception as error:
        print(f"Could not process CSV file: {source_file.name}")
        print(f"Error: {error}")
        return False

    finally:
        try:
            if csv_workbook is not None:
                csv_workbook.Close(False)
        except:
            pass

        try:
            if output_workbook is not None:
                output_workbook.Close(False)
        except:
            pass

        try:
            if excel is not None:
                excel.Quit()
        except:
            pass


# ============================================================
# Run conversion
# ============================================================

for file_path in excel_files:
    print("=" * 70)
    print(f"Processing file: {file_path.name}")

    updated_file = updated_folder / f"{file_path.stem}_updated.xlsx"

    print(f"Output file: {updated_file}")

    original_start = get_file_start(file_path)
    print(f"Original file starts with: {original_start}")

    if file_path.stem.lower() == "open orders with new design":
        success = copy_open_orders_new_design_special(
            source_file=file_path,
            updated_file=updated_file,
            template_file=sensitivity_template
        )
    else:
        success = copy_first_sheet_to_updated_file(
            source_file=file_path,
            updated_file=updated_file,
            template_file=sensitivity_template
        )

    if success:
        print(f"Finished successfully: {updated_file.name}")
    else:
        print(f"Finished with issue: {file_path.name}")


for file_path in csv_files:
    print("=" * 70)
    print(f"Processing CSV file: {file_path.name}")

    updated_file = updated_folder / f"{file_path.stem}_updated.xlsx"

    print(f"Output file: {updated_file}")

    success = convert_csv_using_sensitivity_template(
        source_file=file_path,
        updated_file=updated_file,
        template_file=sensitivity_template
    )

    if success:
        print(f"Finished successfully: {updated_file.name}")
    else:
        print(f"Finished with issue: {file_path.name}")


print("\nFinished processing all Excel and CSV files.")
