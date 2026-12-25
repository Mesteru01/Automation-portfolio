# SAP Export Pipeline | Data Processing & Centralization

A Python-based automation pipeline that converts, transforms, and consolidates SAP exports into structured Excel datasets for operational reporting.

## Technical Architecture

![SAP Export Pipeline Architecture](SAP-export-pipeline-workflow.png)

## Explore the Implementations

### 1. Excel Conversion & Standardization

Converts raw SAP Excel and CSV exports into standardized XLSX files.

- **[View Execution Flow](diagrams/Conversion-workflow.png)**
- **[View Python Script](scripts/Conversion_into_XLSX_REDACTED.py)**

### 2. Data Processing & Centralization

Transforms SAP datasets, applies business rules, and consolidates the results into reporting-ready Excel workbooks.

- **[View Execution Flow](diagrams/Processing-Centralization-workflow.png)**

**Python Implementations:**

- **[Main Controller](scripts/main_REDACTED.py)**
- **[Transformation Engine](scripts/transformation_REDACTED.py)**
- **[Centralization Engine](scripts/centralization_REDACTED.py)**

## Technology Stack

Python · pandas · openpyxl · pywin32 · Windows COM

## Supported Reports

- **Inventory & Stock Management:** MD07, LX03
- **Classification & Production Orders:** CL30N, COOIS
- **Operational Reporting:** Purchasing, receiving, workflow, and open-order datasets

## Source Code Notice

> These scripts are redacted demonstration copies.
> Sensitive organizational identifiers and configuration values have been replaced with `****`.
> 
