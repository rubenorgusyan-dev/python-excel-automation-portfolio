# Excel Data Cleaning & Validation

> Portfolio demonstration. Source code and
> Excel workbooks are not publicly included.

## Project Overview

A Python automation project designed to clean,
validate, and format Excel data.

## Features

- Removes duplicate rows
- Detects missing values
- Detects invalid sales values
- Removes unnecessary whitespace
- Highlights problematic cells
- Applies professional Excel formatting
- Generates a cleaning summary report

## Technologies

- Python
- openpyxl
- Microsoft Excel

## Installation

Install the required Python library:

`py -m pip install openpyxl`

## How to Run

Open the project folder in the terminal and run:

`py data_cleaning.py`

## Files

- raw_data.xlsx - Original sample data
- data_cleaning.py - Python automation script
- cleaned_data.xlsx - Processed Excel file

## Sample Results

- Original rows: 7
- Duplicate rows removed: 1
- Missing values detected: 3
- Invalid sales detected: 1
- Unique rows: 6
- Trimmed cells: 1

Missing and invalid values are highlighted
for review rather than replaced with guessed data.
## Screenshots

### Before Cleaning

![Before Cleaning](data_cleaning_before.png)

### After Cleaning

![After Cleaning](data_cleaning_after.png)

### Cleaning Summary

![Cleaning Summary](data_cleaning_summary.png)
## Author

Ruben Orgusyan

Python & Excel Automation

Personal portfolio project.