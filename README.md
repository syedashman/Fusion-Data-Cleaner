# Fusion Data Cleaner

Fusion Data Cleaner is an Excel and inventory data-cleaning automation application for structured Fusion-field processing. It is designed to review uploaded workbook data, fill the active Fusion columns, and export cleaned output while preserving the original workbook structure and source data.

## Overview

The application processes spreadsheet data using a rule-driven engine that focuses on the active Fusion field set used by the current workflow. It is built around a Streamlit interface for uploading files, processing them, reviewing results, and maintaining local processing history.

The processor works directly with workbook data and keeps the original source workbook intact during processing. Cleaned output is exported as a separate generated file rather than overwriting the source document.

## Key Features

- Upload and process Excel workbooks and CSV files
- Fill active Fusion fields using item-name and description-driven rules
- Preserve original workbook structure, sheet order, and rows during processing
- Export cleaned files separately from the original source file
- Maintain a local processing history for recent runs
- Support custom Fusion rules and a lightweight Rule Studio workflow
- Handle multi-sheet Excel input while keeping the workbook structure intact

## Supported Fusion Fields

The current active Fusion field set is:

- Fusion Itemname
- Fusion Size
- Fusion Color
- Fusion Part
- Fusion Brand
- Fusion Others

THREAD and ZIPPER rows have specialized extraction behavior. Other item families continue to use the current ISEG2NAME-driven item-name extraction behavior where applicable.

## Current Rule Engine

The current engine in [backend/engine/processor.py](backend/engine/processor.py) applies rule-based extraction for item families including THREAD, ZIPPER, BUTTON, RIVET, LABEL, ELASTIC, and PACKING. The logic is designed to:

- preserve existing non-blank Fusion values when present
- skip missing source columns safely
- process each worksheet independently in a multi-sheet workbook
- retain the original rows and workbook structure while filling target fields

## Custom Fusion Rules / Rule Studio

The application includes a custom rules layer for user-defined processing behavior. The current app manages these rules from the configuration directory and stores them in a JSON file used at runtime. This allows the workflow to extend the default extraction behavior without changing the core processor logic.

## Supported Files

The current upload flow supports:

- XLSX
- XLS
- CSV

## Tech Stack

- Python
- Streamlit
- pandas
- openpyxl
- JSON-based custom rule storage

## Project Structure

```text
FusionDataCleaner/
├── app.py
├── .gitignore
├── README.md
├── backend/
│   ├── __init__.py
│   └── engine/
│       ├── __init__.py
│       ├── color_extractor.py
│       └── processor.py
├── config/
│   └── custom_rules.json
├── data/
├── history/
├── test_data/
├── test_brand_organization.py
├── test_comprehensive_org.py
├── test_final_organization.py
├── test_multisheet.py
└── .venv/
```

## Installation

1. Clone the repository.
2. Create a virtual environment if desired.
3. Install project dependencies from the environment used by your local setup.
4. Ensure the required Python packages for Streamlit, pandas, and openpyxl are available.

Example:

```bash
python -m venv .venv
. .venv/bin/activate  # Linux/macOS
.venv\Scripts\Activate.ps1  # Windows PowerShell
pip install streamlit pandas openpyxl
```

## How to Run

From the project root:

```bash
streamlit run app.py
```

Then use the dashboard to upload an Excel file, process it, export the cleaned workbook, and review local history.

## Data Safety

- The source workbook is not overwritten during processing.
- Cleaned output is exported as a separate generated file.
- Existing non-blank Fusion values are preserved by default.
- Worksheet names, row counts, and sheet order are maintained during the processing flow.

## History Retention

The application maintains local processing history files in the history folder for recent processing runs. These files are runtime-generated and are intended to support local review and tracking rather than being part of the core source code.

## Screens / UI Overview

The current application includes a Streamlit dashboard and processing interface with:

- Dashboard overview
- File upload area
- Process workflow
- History and retention review
- Custom rule management / Rule Studio area

## Testing

The repository includes regression-style tests for multi-sheet processing and Fusion-brand organization scenarios. These tests live in the project root and validate workbook processing and output behavior.

## Future Scope

Potential future work may include broader rule tuning, additional item-family handling, and extended validation around custom-rule workflows. The current project status is focused on stable workbook cleaning and export behavior for the active Fusion process.
