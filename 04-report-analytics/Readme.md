# KPI Reporting | Reporting & Analytics

Python automation for generating operational KPI reports from SAP purchasing and goods movement data.

## Project Overview

The automation combines two SAP datasets:

- **ZQME001:** Purchasing orders, materials, and order dates.
- **MB51:** Goods movements, material receipts, and posting dates.

By matching records across both sources, the script calculates operational KPIs and generates a formatted Excel report for a selected reporting period.

## Technical Workflow

![KPI Reporting Workflow](KPI-reporting-workflow.png)

## Key Capabilities

- **Cross-Dataset Matching:** Links purchasing and receiving records using material and purchase-order numbers.
- **KPI Calculation:** Calculates ordered quantities, received quantities, and average order-to-receipt cycle times.
- **Date-Based Analysis:** Filters transactions according to a user-defined reporting period.
- **Data Validation:** Identifies unmatched records, duplicate lookup keys, and invalid negative cycle times.
- **Automated Reporting:** Generates a formatted Excel workbook with calculated KPI results.

## Implementation

**Source Code:** [View Redacted KPI V4 Script](scripts/KPI_V4_REDACTED.py)

## Technology Stack

Python · openpyxl

## Source Code Notice

> This script is a redacted demonstration copy.
> Sensitive organizational identifiers and configuration values have been replaced with `****`.
> The original processing structure has been preserved.

## Navigation

[← Return to Automation Portfolio](../README.md)
