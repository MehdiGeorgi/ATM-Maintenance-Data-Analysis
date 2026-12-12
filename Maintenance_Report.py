# Standard library
from datetime import datetime

# Data analysis
import pandas as pd
import numpy as np
from pathlib import Path

# Excel workbook and formatting
from openpyxl import load_workbook
from openpyxl.styles import (
    Font,
    PatternFill,
    Alignment,
    Border,
    Side
)
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule

# Excel charts
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.drawing.line import LineProperties



# Generate a reproducible synthetic maintenance dataset
np.random.seed(42)

num_records = 1200

# Define invalid data rates for each device
invalid_rates = {
    "CDM": 0.12,
    "PRINTER": 0.35,
    "CARD_READER": 0.60,
    "NETWORK": 0.18,
    "UPS": 0.25
}

devices = np.random.choice(
    ["CDM", "PRINTER", "CARD_READER", "NETWORK", "UPS"],
    size=num_records
)

# Generate valid, invalid, and missing error values
devices = []
errors = []

for device, invalid_rate in invalid_rates.items():
    device_count = num_records // len(invalid_rates)

    invalid_count = int(device_count * invalid_rate)
    missing_count = int(device_count * 0.10)
    valid_count = device_count - invalid_count - missing_count

    device_errors = (
        np.random.randint(0, 101, size=valid_count).tolist()
        + np.random.choice([-10, -5, 101, 120, 150], size=invalid_count).tolist()
        + [None] * missing_count
    )

    np.random.shuffle(device_errors)

    devices.extend([device] * device_count)
    errors.extend(device_errors)

data = {
    "Device": devices,
    "Errors": errors
}


df = pd.DataFrame(data)

conditions = [
    (df["Errors"] >= 0) & (df["Errors"] <=100),
    (df["Errors"] < 0) | (df["Errors"] > 100),
    df["Errors"].isna()
]

choices = [
    "Valid",
    "Invalid",
    "Missing"
]

df["Data_Quality"] = np.select(
    conditions,
    choices,
    default="Unknown"
)

record_counts = df.groupby("Device")["Data_Quality"].value_counts()
result = record_counts.unstack(fill_value=0)
result = result.reindex(
    columns=["Valid", "Invalid", "Missing"]
)

result["Total"] = result[
    ["Valid", "Invalid", "Missing"]
    ].sum(axis=1)

result["Valid_Percent"] = (
    result["Valid"] / result["Total"]
).round(2)

result["Invalid_Percent"] = (
    result["Invalid"] / result["Total"]
).round(2)

result["Missing_Percent"] = (
    result["Missing"] / result["Total"]
).round(2)


result["Quality_Check"]=(
    result["Valid"]+
    result["Invalid"]+
    result["Missing"]
) == result["Total"]

device_summary = (
    df.groupby("Device")["Errors"]
    .agg(["count", "sum", "mean", "max"])
)

device_summary["Total_Records"] = (
    df.groupby("Device").size()
)

device_summary["Missing_Records"] = (
    device_summary["Total_Records"] -
    device_summary["count"]
)

final_report = device_summary.merge(
    result,
    on="Device",
    how="left"
)

final_report = final_report.reset_index()

final_report = final_report.rename(columns={
    "count": "Recorded_Values",
    "sum": "Total_Error_Values",
    "mean": "Average_Error_Value",
    "max": "Maximum_Error_Value"
})

final_report = final_report.reindex(columns=[
    "Device",
    "Total_Records",
    "Recorded_Values",
    "Missing_Records",
    "Total_Error_Values",
    "Average_Error_Value",
    "Maximum_Error_Value",
    "Valid",
    "Invalid",
    "Missing",
    "Total",
    "Valid_Percent",
    "Invalid_Percent",
    "Missing_Percent",
    "Quality_Check"
])

# Define the output directory relative to this script
BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "Report"

# Save the maintenance report
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

final_report.to_excel(
    OUTPUT_DIR / "Maintenance_Report.xlsx",
    index=False,
    startrow=3
)



# Open the generated Excel workbook for editing
workbook = load_workbook("pandas/Report/Maintenance_Report.xlsx")
# Select the active worksheet
worksheet = workbook.active
# Rename the active worksheet
worksheet.title = "Maintenance Report"


# Format header cells
for cell in worksheet[4]:
    cell.font = Font(size=12, bold=True, color="FFFFFF")
    cell.fill = PatternFill(
        fill_type="solid",
        fgColor="1F4E78"
        )
    cell.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

# Set the header row height
worksheet.row_dimensions[4].height = 30


# Find the maximum content length and adjust each column width
for column in worksheet.columns:
    max_length = 0

    for cell in column:
        if cell.value is not None:
            max_length = max(max_length, len(str(cell.value)))

    column_letter = get_column_letter(column[0].column)
    worksheet.column_dimensions[column_letter].width = max_length + 5


# Apply percentage formatting to report columns
percentage_columns = [
    "Valid_Percent",
    "Invalid_Percent",
    "Missing_Percent"
]

# Define columns for numerical formatting
integer_columns = [
    "Total_Records",
    "Recorded_Values",
    "Missing_Records",
    "Valid",
    "Invalid",
    "Missing",
    "Total"
]

# Define columns for decimal formatting
decimal_columns = [
    "Total_Error_Values",
    "Average_Error_Value",
    "Maximum_Error_Value"
]

# Define number formats for report columns
number_formats = {}

number_formats.update({
    column: "0.00%" for column in percentage_columns
})

number_formats.update({
    column: "0" for column in integer_columns
})

number_formats.update({
    column: "0.00" for column in decimal_columns
})

# Apply number formats to report data
for header_cell in worksheet[4]:
    number_format = number_formats.get(header_cell.value)

    if number_format is not None:
        for row in worksheet.iter_rows(
            min_row=5,
            max_row=worksheet.max_row,
            min_col=header_cell.column,
            max_col=header_cell.column
        ):
            row[0].number_format = number_format

critical_fill = PatternFill(fill_type="solid",fgColor="FFFFC7CE",bgColor="FFFFC7CE")
critical_font = Font(size=10,bold=True, color="FF9C0006")

attention_fill = PatternFill(fill_type="solid", fgColor="FFFFFF99", bgColor="FFFFFF99")
attention_font = Font(size=10, bold=True, color="FF999900")

acceptable_fill = PatternFill(fill_type="solid", fgColor="FF66FF66", bgColor="FF66FF66")
acceptable_font = Font(size=10, bold=True, color="FF006633")

# Apply conditional formatting to Invalid_Percent
for cell in worksheet[4]:
    if cell.value == "Invalid_Percent":
        column_letter = get_column_letter(cell.column)
        cell_range = f"{column_letter}5:{column_letter}{worksheet.max_row}"

        formatting_rules = [
            ("greaterThan", ["0.50"], critical_fill, critical_font),
            ("between", ["0.20", "0.50"], attention_fill, attention_font),
            ("lessThan", ["0.20"], acceptable_fill, acceptable_font)
        ]

        for operator, formula, fill, font in formatting_rules:
            worksheet.conditional_formatting.add(
                cell_range,
                CellIsRule(
                    operator=operator,
                    formula=formula,
                    fill=fill,
                    font=font
                )
            )

# Define a thin border for report cells
thin_border = Border(
    left=Side(style="thin", color="FFB4C6E7"),
    right=Side(style="thin", color="FFB4C6E7"),
    top=Side(style="thin", color="FFB4C6E7"),
    bottom=Side(style="thin", color="FFB4C6E7")
)

# Apply borders to all report cells
for row in worksheet.iter_rows(
    min_row=4,
    max_row=worksheet.max_row,
    min_col=1,
    max_col=worksheet.max_column
):
    for cell in row:
        cell.border = thin_border

        
# Enable filtering for all report columns
worksheet.auto_filter.ref = f"A4:{get_column_letter(worksheet.max_column)}{worksheet.max_row}"

# Merge cells for report title and information
worksheet.merge_cells("B1:O1")
worksheet.merge_cells("B2:O2")
worksheet.merge_cells("B3:O3")

# Center report information across columns
for row in range(1, 4):
    worksheet.cell(row=row, column=2).alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

# Set row heights for report header
worksheet.row_dimensions[1].height = 35
worksheet.row_dimensions[2].height = 25
worksheet.row_dimensions[3].height = 22

# Set the report title
worksheet["B1"] = "ATM Maintenance Data Quality Report"
worksheet["B2"] = "Maintenance Analysis & Data Quality Assessment"
# Set the report generation date
worksheet["B3"] = f"Report Date: {datetime.now().strftime('%Y-%m-%d')}"

# Format the main report title
worksheet["B1"].font = Font(
    name="Calibri",
    size=18,
    bold=True,
    color="1F4E78"
)

# Format the report subtitle
worksheet["B2"].font = Font(
    name="Calibri",
    size=11,
    italic=True,
    color="666666"
)

# Format the report date
worksheet["B3"].font = Font(
    name="Calibri",
    size=10,
    color="7F7F7F"
)

# Freeze header rows and first column
worksheet.freeze_panes = "B5"


# Create a new worksheet for the summary
summary_sheet = workbook.create_sheet("Summary")

# Add the summary dashboard title
summary_sheet["A1"] = "ATM Maintenance Summary Dashboard"

# Merge cells for the dashboard title
summary_sheet.merge_cells("A1:F1")

# Format the dashboard title
summary_sheet["A1"].font = Font(
    name="Calibri",
    size=16,
    bold=True,
    color="FFFFFFFF"
)

summary_sheet["A1"].fill = PatternFill(
    fill_type="solid",
    fgColor="FF1F4E78"
)

summary_sheet["A1"].alignment = Alignment(
    horizontal="center",
    vertical="center"
)

# Add the dashboard generation date
summary_sheet["A2"] = f"Report Date: {datetime.now().strftime('%Y-%m-%d')}"

summary_sheet["A2"].font = Font(
    name="Calibri",
    size=10,
    color="FF666666"
)

# Set the title row height
summary_sheet.row_dimensions[1].height = 35

# Calculate summary KPIs (Key Performance Indicators)
total_devices = len(final_report)

total_records = final_report["Total_Records"].sum()

valid_records = final_report["Valid"].sum()

invalid_records = final_report["Invalid"].sum()

missing_records = final_report["Missing"].sum()

# Merge cells for KPI cards
kpi_ranges = [
    "A4:B4", "A5:B5",
    "E4:F4", "E5:F5",
    "A7:B7", "A8:B8",
    "E7:F7", "E8:F8",
    "A10:F10", "A11:F11"
]
for cell_range in kpi_ranges:
    summary_sheet.merge_cells(cell_range)



kpi_cards = [
    {
        "title_cell": "A4",
        "value_cell": "A5",
        "title": "TOTAL DEVICES",
        "value": total_devices
    },
    {
        "title_cell": "E4",
        "value_cell": "E5",
        "title": "TOTAL RECORDS",
        "value": total_records
    },
    {
        "title_cell": "A7",
        "value_cell": "A8",
        "title": "VALID RECORDS",
        "value": valid_records
    },
    {
        "title_cell": "E7",
        "value_cell": "E8",
        "title": "INVALID RECORDS",
        "value": invalid_records
    },
    {
        "title_cell": "A10",
        "value_cell": "A11",
        "title": "MISSING RECORDS",
        "value": missing_records
    }
]


# Format the KPI cards
for card in kpi_cards:
    summary_sheet[card["title_cell"]] = card["title"]
    summary_sheet[card["value_cell"]] = card["value"]
    #Style the KPI title
    summary_sheet[card["title_cell"]].font = Font(
        name="Calibri",
        size=10,
        bold=True,
        color="FFFFFFFF"
    )
    summary_sheet[card["title_cell"]].fill = PatternFill(
        fill_type="solid",
        fgColor="FF1F4E78"
    )
    # Style the KPI value
    summary_sheet[card["value_cell"]].font = Font(
        name="Calibri",
        size=20,
        bold=True,
        color="FF1F4E78"
    )
    summary_sheet[card["value_cell"]].fill = PatternFill(
        fill_type="solid",
        fgColor="FFB4C7E7"
    )

    # Set row heights
    summary_sheet.row_dimensions[
        summary_sheet[card["title_cell"]].row
    ].height = 25

    summary_sheet.row_dimensions[
        summary_sheet[card["value_cell"]].row
    ].height = 40

    # Center the title and value
    for cell in [card["title_cell"], card["value_cell"]]:
        summary_sheet[cell].alignment = Alignment(
            horizontal="center",
            vertical="center"
        )
        
# Set dashboard column widths
for column in ["A", "B", "E", "F"]:
    summary_sheet.column_dimensions[column].width = 15

for column in ["C", "D"]:
    summary_sheet.column_dimensions[column].width = 5

summary_sheet.freeze_panes = "A4"

# Create a worksheet for chart source data
chart_data_sheet = workbook.create_sheet("Chart Data")

# Define chart source data
chart_data = [
    ["Data Quality", "Records"],
    ["Valid", valid_records],
    ["Invalid", invalid_records],
    ["Missing", missing_records]
]

# Write chart source data to worksheet
for row in chart_data:
    chart_data_sheet.append(row)

# Create a bar chart
chart = BarChart()

# Configure chart titles and axes
chart.title = "Data Quality Overview"
chart.y_axis.title = "Number of Records"
chart.x_axis.title = "Data Quality"


# Set chart dimensions
chart.width = 16
chart.height = 11

# Add data to chart
data = Reference(
    chart_data_sheet,
    min_col=2,
    min_row=1,
    max_row=4
)
chart.add_data(data, titles_from_data=True)

# Define chart categories
categories = Reference(
    chart_data_sheet,
    min_col=1,
    min_row=2,
    max_row=4
)
chart.set_categories(categories)

# Configure chart data labels
chart.dataLabels = DataLabelList(
    showVal=True,
    showLegendKey=False,
    showCatName=False,
    showSerName=False
)

# Define colors for Valid, Invalid, and Missing records
colors = ["1F4E78", "CC0000", "70AD47"]

for index, color in enumerate(colors):
    point = DataPoint(idx=index)
    point.graphicalProperties = GraphicalProperties(solidFill=color)
    chart.series[0].data_points.append(point)

# Set a light color for horizontal gridlines
chart.y_axis.majorGridlines.graphicalProperties = GraphicalProperties(
    ln=LineProperties(solidFill="E7E6E6")
)

# Set chart and plot area background colors
chart.plot_area.spPr = GraphicalProperties(
    solidFill="FFFFFF"
)

# Set chart background color
chart.graphical_properties = GraphicalProperties(
    solidFill="D9E1F2"
)

chart.layout = Layout(
    manualLayout=ManualLayout(
        x=0.05,
        y=0.10,
        w=0.90,
        h=0.65
    )
)

# Add chart to the Summary sheet
summary_sheet.add_chart(chart, "A14")


# Save the updated Excel workbook
workbook.save("pandas/Report/Maintenance_Report.xlsx")



