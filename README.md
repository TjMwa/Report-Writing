# Data Analysis & Reporting Tool (`RepWri.py`)

## Overview
**RepWri.py** is a Python-based automation tool designed to streamline the process of analyzing financial/service data and generating professional PDF reports. It ingests raw data (CSV or Excel), performs statistical analysis, generates visualizations, and compiles everything into a polished "Executive Data Report".

## Features
- **📊 Automated Analysis**: Calculates total revenue, average transaction value, top-performing services, and identifies key customer insights.
- **📈 Data Visualization**: Automatically generates bar charts showing revenue distribution by service category using `seaborn` and `matplotlib`.
- **📄 Professional PDF Output**: Produces a clean, branded PDF report with:
  - Executive Summary
  - Embedded Charts
  - Business Insights
  - Detailed Transaction Logs
- **🖥️ User-Friendly Interface**: Uses native Windows Explorer dialogs for selecting input files and choosing where to save the report (no command-line arguments needed).
- **flexible Input**: Supports both `.csv` and Excel (`.xlsx`, `.xls`) file formats.

## Prerequisites
Ensure compile Python 3.x is installed along with the following libraries:

- `pandas` (Data manipulation)
- `matplotlib` (Plotting)
- `seaborn` (Styling plots)
- `fpdf` (PDF generation)
- `openpyxl` (For reading Excel files)

## Installation
1.  Clone or download this repository.
2.  Install the required dependencies using pip:

```bash
pip install pandas matplotlib seaborn fpdf openpyxl
```

## Input Data Format
The script expects a data file (CSV or Excel) with the following **required columns**. Additional columns are ignored but preserved in the detailed log.

| Column Name | Description | Format Example |
| :--- | :--- | :--- |
| **Date** | The date of the transaction | `2026-01-01` or `01/01/2026` |
| **Service** | The category of service provided | `Web Design`, `Data Analysis` |
| **Cost** | The transaction value/cost | `1200.50` (numeric) |
| **Customer** | The name of the client/customer | `Alice Johnson` |

**Example `data.csv`:**
```csv
Date,Service,Cost,Customer
2026-01-01,Web Design,1200.50,Alice Johnson
2026-01-05,Data Analysis,2500.00,Bob Smith
```

## Usage
1.  **Run the script**:
    ```bash
    python RepWri.py
    ```
2.  **Select Data File**: A dialog window will appear. Navigate to and select your input file (e.g., `data.csv`).
3.  **Save Report**: A "Save As" dialog will appear. Choose the folder and filename for your output PDF (e.g., `January_Report.pdf`).
4.  **Completion**: The script will print "Done!" in the console, and your PDF will be ready in the selected location.

## Troubleshooting
- **Missing Columns**: Ensure your input file has headers exactly matching `Date`, `Service`, `Cost`, and `Customer`. Data is case-sensitive.
- **Date Errors**: The script attempts to parse multiple date formats, but standard `YYYY-MM-DD` or `DD/MM/YYYY` is recommended.
- **File Access**: Close the CSV/Excel file in other programs before running the script to avoid permission errors.
