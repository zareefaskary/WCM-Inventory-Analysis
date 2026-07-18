# WCM Device Inventory Analysis Tool

**Created by:** Zareef Askary

## 📖 Overview
The **WCM Device Inventory Analysis Tool** is a Python-based GUI application designed to automate month-over-month inventory tracking. It reads raw device inventory data from Excel, filters by specific countries, calculates the variance between the previous month and the current month, and exports a clean, formatted report highlighting only the devices that had a change in inventory.

## ✨ Key Features
- **User-Friendly GUI**: Built with `tkinter`, allowing easy file selection and multi-country filtering.
- **Hidden Row Handling**: Uses `openpyxl` to read data correctly, even if rows are hidden in the source Excel file.
- **Multi-Country Processing**: Accepts a comma-separated list of country codes (e.g., `CN, DE, AU`) and generates a separate tab in the output file for each country.
- **Smart Data Cleaning**: Automatically fills down hierarchical categories (Business Unit, Product) and filters out empty separator/header rows.
- **Change Detection**: Only outputs rows where a physical change in inventory occurred (Current Month - Previous Month ≠ 0).
- **Auto-Formatting**: Automatically adjusts column widths in the final Excel output for readability.
- **Threaded Execution**: Runs the data processing in a background thread so the GUI remains responsive.

## 📋 Prerequisites
- **Python 3.x** installed on your Windows machine.

## 📦 Installation & Dependencies
Before running the script, you need to install the required Python libraries. Open your command prompt or terminal and run the following command:

```bash
pip install pandas openpyxl numpy
```

*(Note: `tkinter` is built into standard Python installations and does not need to be installed).*

## 📂 Expected Input Format
The tool expects an Excel file with the following structure:
- **Headers**: Located in **Row 5**.
- **Data**: Starts in **Row 6**.
- **Required Columns**: 
  - `Country` (Used for filtering)
  - `KMAT-SET.Business Unit` & `Product` (Hierarchical categories)
  - `Storage Type` & `Demo/Loan/Sales` (Used to filter out empty rows)
  - **Month Columns**: The last two columns must represent the previous month and the current month (e.g., `Feb`, `Mar`).

## 🖥️ How to Use

1. **Run the Application**:
   ```bash
   python WCM_Inventory_Analysis.py
   ```

2. **Fill in the GUI Fields**:
   - **Input Excel File**: Browse and select your raw inventory Excel file.
   - **Sheet Name**: Enter the exact name of the sheet (Default: `Units`).
   - **Countries**: Enter the country codes you want to analyze, separated by commas (e.g., `CN, DE, AU`).
   - **Output Folder**: Choose the directory where the final report will be saved.

3. **Execute**:
   - Click the **Run Analysis** button.
   - Watch the **Progress Log** at the bottom for real-time updates.
   - The tool will generate a timestamped file named: `WCM_Analysis_{COUNTRIES}_{TIMESTAMP}.xlsx`.

## 📜 License
Free to use and modify for internal business automation purposes.