# ATM Maintenance Data Analysis & Excel Dashboard

## Project Overview

This project analyzes ATM maintenance data using Python and Pandas and generates a formatted Excel report with an interactive-style summary dashboard.

The project uses synthetic maintenance records to demonstrate data analysis, data quality assessment, and automated Excel reporting.

## Dashboard Preview

The following image shows the generated Excel dashboard:

![ATM Maintenance Dashboard](images/dashboard-preview.png)

## Key Features

- Generate a reproducible synthetic dataset containing 1,200 maintenance records.
- Analyze maintenance records for different ATM components.
- Identify valid, invalid, and missing data.
- Calculate error statistics and data quality percentages.
- Perform data quality checks.
- Generate a structured Excel report.
- Create a summary dashboard with KPI cards.
- Visualize data quality using a color-coded chart.
- Apply conditional formatting to highlight data quality levels.

## Technologies Used

- Python
- Pandas
- NumPy
- OpenPyXL
- Excel

## Project Structure

```text
pandas/
│
├── Maintenance_Report.py
├── README.md
│
└── Report/
    └── Maintenance_Report.xlsx
```

## Output

The program generates an Excel workbook containing:

- **Summary:** KPI cards and a data quality chart.
- **Maintenance Report:** Detailed maintenance data analysis.
- **Chart Data:** Source data used for visualization.


## Requirements

- Python 3.8.2
- Pandas 2.0.3
- NumPy 1.24.4
- OpenPyXL 3.1.5

## How to Run

1. Install the required Python libraries:

```bash
pip install -r requirements.txt
```

2. Run the script using one of the following methods:

**From the project directory (`pandas`):**

```bash
python Maintenance_Report.py
```

**From the parent directory:**

```bash
python pandas/Maintenance_Report.py
```

3. Open the generated Excel report in the `Report` folder.

3. Open the generated Excel report in the `Report` folder.

## Notes

This project uses synthetic data for demonstration and portfolio purposes. It does not contain real customer or ATM operational data.