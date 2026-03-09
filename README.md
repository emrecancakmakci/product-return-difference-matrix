# Automated Data Reconciliation Tool

This project provides an automated solution to compare and reconcile inventory/return records from two different database systems. Built with a user-friendly graphical interface, it eliminates manual Excel work by processing raw data exports and generating a formatted comparison matrix.

## Features
* **Automated Data Processing:** Cleans, formats, and standardizes raw data (handling dates, string replacements, and type conversions) from different sources.
* **Data Aggregation & Merging:** Automatically generates pivot tables for both datasets and merges them based on SKU codes using an outer join.
* **Visual Reporting:** Exports the final comparison matrix to a new Excel file with automated color-coding (blue and grey fills) for easier visual analysis.
* **User-Friendly GUI:** Simple desktop interface built with Tkinter, allowing non-technical users to select files and generate reports with a single click.

## Technologies Used
* **Python**
* **Pandas:** For data manipulation, cleaning, and pivot table generation.
* **Openpyxl:** For automated Excel formatting and cell coloring.
* **Tkinter:** For the graphical user interface (GUI).

## How to Run
1. Ensure you have Python installed on your system.
2. Clone this repository to your local machine.
3. Install the required libraries:
   ```bash
   pip install pandas openpyxl
4. Run the application:
   ```bash
   python Iade.py
5. Use the graphical interface to select your input Excel files and specify the save location for the generated matrix.
