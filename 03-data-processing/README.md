## Project Overview
This project is an automated Python pipeline developed to streamline the daily processing, cleaning, and consolidation of multiple SAP data exports. Built as a personal workflow optimization tool, it eliminates manual spreadsheet manipulation by automatically ingesting raw reports, applying necessary transformations, and aggregating the data into a centralized master dashboard.

![View SAP Export Pipeline Workflow](diagrams/SAP-export-pipeline-workflow.png)

## Core Technologies
The pipeline relies on the following libraries to handle everything from heavy data manipulation to native Windows application control:

* **pandas:** Serves as the core engine for data ingestion, cleaning, deduplication, merging, and executing complex business logic across various reports.
* **pywin32:** Automates native Excel operations via COM objects, specifically used to open raw files and automatically apply mandatory corporate sensitivity templates before extraction.
* **openpyxl:** Handles the final presentation layer by adjusting column widths, wrapping text, freezing headers, and applying filter dropdowns to the output files.

## Architecture & Processing Logic
* **Phase 1 - Ingestion & Standardization:** The script scans designated local directories for raw SAP exports (CSV and Excel). It converts CSVs into native XLSX formats, extracts specific target worksheets, and applies required internal security labels before saving them to a staging folder.
* **Phase 2 - Transformation:** The central orchestrator maps each standardized file to its specific cleaning function. It isolates target data using specific item prefixes, standardizes date formats, and dynamically renames internal plant codes to readable regional formats. It also includes specific workarounds to prevent OneDrive synchronization blocks during saving.
* **Phase 3 - Consolidation:** Before merging, the system strictly validates all file headers against predefined structures. Once verified, it aggregates regional stock and order files into a unified master dashboard workbook with categorized sheets and automated change logs.

## Supported Reports
The pipeline is modular and configured to process various standard and custom SAP exports, including:

* Inventory & Stock Management (e.g., MD07 across multiple regions, LX03)
* Classification & Production Orders (e.g., CL30N, COOIS variants)
* Custom Regional Workflow, Receiving, and Open Order Reports
