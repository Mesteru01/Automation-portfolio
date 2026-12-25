# NOTICE: REDACTED PORTFOLIO COPY
# Sensitive organizational values have been replaced with "****".
# Function structure and processing order are retained; this copy is not runnable.
# Publication requires an independent confidentiality review.

from pathlib import Path

from transformation import (
    process_cl30n_updated,
     # process_lx03_updated,
     # process_md07_updated,
     # process_workflow_zita_style_updated,
    process_pkt_updated_incomplete,
     # process_zqme001_updated_incomplete,
     # process_coois_connector_updated,
     # process_coois_pa_bpa_ma_ka_updated,
     # process_raport_awf_jovic_updated,
     # process_open_orders_with_new_design_updated,
    process_carcase_receptionate_updated,
    process_neincarcate_in_pkt_updated,
     # process_comenzi_pmk_pmv_updated,
     # process_zo012_updated_incomplete,
)

BASE_FOLDER = Path(__file__).parent

OUTPUT_FOLDER = BASE_FOLDER / "Output"
OUTPUT_FOLDER.mkdir(exist_ok=True)


FILES_TO_PROCESS = {
    "CL30N_updated.xlsx": process_cl30n_updated,
    # "LX03_updated.xlsx": process_lx03_updated,
    # "MD07 China_updated.xlsx": process_md07_updated,
    # "MD07 DPR_updated.xlsx": process_md07_updated,
    #"MD07 Mexico_updated.xlsx": process_md07_updated,
    #"MD07 Tunisia_updated.xlsx": process_md07_updated,
    #"Workflow Zita Style_updated.xlsx": process_workflow_zita_style_updated,
    "PKT_updated.xlsx": process_pkt_updated_incomplete,
    #"ZQME001_updated.xlsx": process_zqme001_updated_incomplete,
    #"COOIS Connector_updated.xlsx": process_coois_connector_updated,
    #"COOIS PA BPA MA KA_updated.xlsx": process_coois_pa_bpa_ma_ka_updated,
    #"Raport AWF Jovic_updated.xlsx": process_raport_awf_jovic_updated,
    #"Open Orders with New Design_updated.xlsx": process_open_orders_with_new_design_updated,
    "Carcase receptionate_updated.xlsx": process_carcase_receptionate_updated,
    "Neincarcate in PKT_updated.xlsx": process_neincarcate_in_pkt_updated,
    #"Comenzi **** ****_updated.xlsx": process_comenzi_pmk_pmv_updated,
    # "ZO012_updated.xlsx": process_zo012_updated_incomplete,

}


successful_files = []
failed_files = []
missing_files = []


for file_name, processor in FILES_TO_PROCESS.items():
    input_file = BASE_FOLDER / file_name
    output_file = OUTPUT_FOLDER / file_name.replace(
        "_updated.xlsx",
        "_final.xlsx",
    )

    if not input_file.exists():
        print(f"File not found: {file_name}")
        missing_files.append(file_name)
        print("-" * 50)
        continue

    print(f"Processing: {file_name}")

    try:
        actual_output_file = processor(input_file, output_file)
        successful_files.append(file_name)
        print(f"Saved: {actual_output_file or output_file}")
    except Exception as error:
        failed_files.append((file_name, error))
        print(f"FAILED: {file_name}")
        print(f"Reason: {error}")

    print("-" * 50)


print("Processing summary")
print(f"Successful: {len(successful_files)}")
print(f"Failed: {len(failed_files)}")
print(f"Missing: {len(missing_files)}")

if failed_files:
    print("Failed files:")
    for file_name, error in failed_files:
        print(f"  - {file_name}: {error}")

if missing_files:
    print("Missing files:")
    for file_name in missing_files:
        print(f"  - {file_name}")

print("All available files have been processed.")
