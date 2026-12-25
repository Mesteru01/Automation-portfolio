# SAP Data Extraction Automation

A collection of Python automation projects designed to extract, validate, and maintain operational data from SAP.

## Project Overview

This project focuses on reducing repetitive SAP reporting tasks through automated data extraction, incremental updates, and reliable Excel integration.

The automation covers several SAP transactions:

## Technical Architecture

![SAP Data Extraction Architecture](sap-data-extraction-architecture-v1.png)

### CL30N | Material Classification Automation

Automates the extraction of SAP material classification data using Python and SAP GUI Scripting

#### CL30N Implementation

- **Execution Flow:** [View CL30N Workflow Diagram](diagrams/CL30N-workflow.png)
- **Source Code:** [View CL30N script](scripts/Export_cl30n_REDACTED.py)

### COOIS | Planned Orders Automation

Automates SAP planned-order component extraction, identifies newly appearing records, and highlights changes in Excel.

- **Execution Flow:** [View COOIS Workflow Diagram](diagrams/COOIS-workflow.png)
- **Source Code:** [View COOIS Script](scripts/Export_coois_REDACTED.py)

### MB51 | Goods Movements Automation

Automates SAP goods movement extraction and maintains historical Excel records through incremental updates, duplicate prevention, and a four-day reporting overlap.

- **Execution Flow:** [View MB51 Workflow Diagram](diagrams/MB51-workflow.png)
- **Source Code:** [View MB51 Script](scripts/Export_mb51_REDACTED.py)

### ZQ_ME_001 | Purchasing Orders Automation

Automates SAP purchasing-order extraction and maintains an updated Excel dataset using incremental imports, duplicate detection, and a four-day reporting overlap.

- **Execution Flow:** [View ZQ_ME_001 Workflow Diagram](diagrams/ZQME001-workflow.png)
- **Source Code:** [View ZQ_ME_001 Script](scripts/Export_zqme001_REDACTED.py)

### V/LD - Sales Reporting
Planned future automation.

## Technical Approach

The project uses:

- Python
- SAP GUI Scripting
- pywin32
- pywinauto
- openpyxl
- Windows COM automation

## Key Features

- Automated SAP transaction navigation
- SAP screen and status verification
- Windows dialog handling
- Incremental Excel updates
- Duplicate detection
- Data validation
- Recovery mechanisms
- Controlled error handling

## Development Status

The CL30N, COOIS, MB51, and ZQ_ME_001 automation scripts are implemented.

V/LD automation is planned.

## Source Code

The implementations are being reviewed for public documentation and sanitized publication.

## Portfolio

[Return to Automation Portfolio](https://github.com/Mesteru01/Automation-portfolio)
