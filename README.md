# Automation-portfolio
Welcome to my automation portfolio!

I'm Cristian-Mihai COSTENAR, a self-taught programmer focused on simplifying repetitive business processes through software.

My projects primarily involve Python, SAP GUI Scripting, Excel automation, and data processing, with an emphasis on improving efficiency, reducing manual work, and making operational information more accessible.

This portfolio documents my automation projects, their technical architecture, and how they connect to real-world business workflows.

## Project Overview

My automation projects are organized into several interconnected areas:

### 1. Connector Ordering & Material Creation
Automating SAP material creation, pricing, purchasing information records, and supporting connector ordering workflows.

### 2. SAP Data Extraction
Automating SAP reports, including CL30N, COOIS, MB51, and ZQ_ME_001, with a focus on reliable exports and incremental data updates.

### 3. Reporting & Analytics
Transforming operational data into meaningful reports, including order tracking, goods receipts, and KPI calculations.

### 4. Data Processing & Centralization
Cleaning, transforming, and consolidating multiple SAP and Excel datasets into structured information.

### 5. PLM & Workflow Automation
Developing tools to improve workflow visibility, request tracking, and operational coordination.

### 6. Supporting Tools & Integrations
Additional Python, Excel VBA, and API-based utilities developed to simplify repetitive tasks.

---

## System Architecture

```mermaid
flowchart TD
    SAP["SAP GUI"]

    SAP --> ZQ["ZQ_ME_001<br/>Purchasing Orders"]
    SAP --> MB["MB51<br/>Goods Movements"]
    SAP --> CL["CL30N<br/>Material Classification"]
    SAP --> CO["COOIS<br/>Planned Orders"]

    ZQ --> ZQX["ZQME001.xlsx"]
    MB --> MBX["MB51.xlsx"]
    CL --> CLX["CL30N.xlsx"]
    CO --> COX["COOIS.xlsx"]

    ZQX --> KPI["KPI Reporting"]
    MBX --> KPI

    ZQX --> PKT["PKT Ordering Preparation"]
    CLX --> PKT

    KPI --> REPORT["Excel KPI Reports"]
    PKT --> ORDERS["Ordering Workbooks"]
```
