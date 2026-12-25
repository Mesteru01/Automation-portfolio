# SAP Data Extraction Automation

Python-based automation for extracting, validating, and maintaining operational SAP datasets.

## Technical Architecture

![SAP Data Extraction Architecture](diagrams/sap-data-extraction-architecture-v1.png)

## Explore the Automations

### 1. CL30N | Material Classification

Automates the extraction of SAP material classification data.

- **[View Execution Flow](diagrams/CL30N-workflow.png)**
- **[View Redacted Source Code](scripts/Export_cl30n_REDACTED.py)**

### 2. COOIS | Planned Orders

Extracts planned-order component requirements, identifies newly appearing records, and highlights changes in Excel.

- **[View Execution Flow](diagrams/COOIS-workflow.png)**
- **[View Redacted Source Code](scripts/Export_coois_REDACTED.py)**

### 3. MB51 | Goods Movements

Maintains historical goods movement records using incremental updates, duplicate prevention, and overlapping reporting periods.

- **[View Execution Flow](diagrams/MB51-workflow.png)**
- **[View Redacted Source Code](scripts/Export_mb51_REDACTED.py)**

### 4. ZQ_ME_001 | Purchasing Orders

Maintains historical purchasing datasets through incremental imports, validation, and duplicate detection.

- **[View Execution Flow](diagrams/ZQME001-workflow.png)**
- **[View Redacted Source Code](scripts/Export_zqme001_REDACTED.py)**

### 5. V/LD | Sales Reporting

**Status:** Planned development.

## Technology Stack

- Python
- SAP GUI Scripting
- pywin32
- pywinauto
- openpyxl
- Windows COM Automation

## Development Status

**Implemented:**
- CL30N
- COOIS
- MB51
- ZQ_ME_001

**Planned:**
- V/LD

## Source Code Notice

Published scripts are redacted demonstration copies.

Sensitive organizational identifiers, configuration values, and internal references have been replaced with `****`.

The original automation structure and execution sequence have been preserved.

These versions are intended for portfolio demonstration rather than production execution.

## Navigation

[← Return to Automation Portfolio](../README.md)
