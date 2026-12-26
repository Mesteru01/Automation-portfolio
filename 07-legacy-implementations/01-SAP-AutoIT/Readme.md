## Overview
This **AutoIt SAP Automation Script** streamlines complex SAP GUI workflows for Material Master creation, multi-language text population, regional plant maintenance, sales price setup (`VK31`), and purchasing info records (`ME11`).

## Key Capabilities

* **Execution Safety Controls:** Features an integrated interrupt handler triggered via the `ESC` key (`TogglePause` / `PSleep`), enabling real-time script pausing and resumption without losing input state.
* **Multi-Language Description Processing:** Sequentially pastes product descriptions across five language fields.
* **Multi-Plant Regional Configuration:** Automatically sets up plant views for specific regional codes and standard plant templates.
* **Automated Sales Pricing (`VK31`):** Configures condition records (`PR00`), manages sales organizations and distribution channels, and sets default material prices and currency options.
* **Purchasing Info Record Creation (`ME11`):** Automatically inputs standard order quantities, net pricing, and validity parameters.

![SAP-AutoIT-worfklow](SAP-AutoIT-workflow.png)


## Process Workflow

1. **Initial Text Population:** Navigates to the model interface, opens tab configurations, and copies multi-language master data from clipboard inputs.
2. **Plant View Sequential Traversal:** Automates tab transitions through *Vertrieb*, *Einkauf*, *Disposition (1–4)*, *Werksdaten/Lagerung*, *Buchhaltung*, and *Kalkulation*.
3. **Sales Pricing Setup (`VK31`):** Expands material price tables, clears preset fields, sets condition type `PR00`, assigns pricing values and saves.
4. **Purchasing Info Record (`ME11`):** Enters normal order quantities, populates net pricing, updates validity dates, and commits records to SAP.

## Prerequisites & Configuration

* **Runtime Environment:** AutoIt v3 on Windows.
* **Target Application:** SAP GUI for Windows.
* **Display Coordinates:** Mouse operations rely on fixed screen coordinates. Window layout, screen resolution, and DPI scaling must match standard system defaults or be recalibrated in the script before running.


