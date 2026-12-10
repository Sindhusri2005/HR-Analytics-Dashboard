# Dynamic HR Analytics Dashboard

A full-stack, Power BI-inspired **HR Analytics Dashboard** built with **Python, Flask, Pandas, OpenPyXL, HTML5, CSS3, JavaScript, and Chart.js**.

Upload **any** employee Excel workbook (`.xlsx` or `.xlsm`) and automatically generate dynamic KPI cards, interactive visualizations, data quality diagnostics, multi-filter exploration, and filtered Excel exports—with **zero hardcoded employee records or static chart data**.

---

## Features

- **Universal Excel Upload (`.xlsx`, `.xlsm`)**: Drag-and-drop or file browser upload with size/type validation and clear error reporting for invalid or empty workbooks.
- **Multi-Sheet & Flexible Header Detection**: Select any worksheet when multiple tabs exist; automatically detects header rows even when sheets start with title banners or blank rows.
- **Intelligent Dynamic Column Detection + Manual Mapping**: Recognizes varied HR column names (`Dept` / `Department`, `EmpID` / `Staff ID`, `MonthlyIncome` / `Salary`, `Sex` / `Gender`, etc.) and lets you manually verify or override mappings anytime.
- **Data Cleaning & Quality Summary**: Removes empty rows/columns and exact duplicate records, handles missing values safely, and previews the first 10 rows alongside column type inference.
- **Dynamic KPI Cards**: Computes *Total Employees*, *Active Employees*, *Attrition Count*, *Attrition Rate*, *Average Age*, *Average Salary*, *Male Employees*, and *Female Employees* only when the required columns are present (never fabricates metrics).
- **Adaptive Chart.js Visualizations**: Automatically generates Bar, Horizontal Bar, Grouped Bar, Pie, Donut, and Histogram charts based on detected columns and data types.
- **Interactive Filtering & Export**: Filter live by Department, Gender, Job Role, Age Range, or free-text employee search, reset filters in one click, and download the filtered dataset as a formatted `.xlsx` workbook.

---

## Project Structure

```text
hr_analytics_dashboard/
├── app.py
├── requirements.txt
├── README.md
├── .gitignore
├── uploads/
│   └── .gitkeep
├── templates/
│   └── index.html
└── static/
    ├── css/
    │   └── style.css
    └── js/
        └── dashboard.js
```

---

## Setup & Run Locally

```bash
# 1. Navigate to the project directory
cd hr_analytics_dashboard

# 2. (Optional) Create and activate a virtual environment
python -m venv venv
# Windows PowerShell:
.\venv\Scripts\Activate.ps1
# macOS / Linux:
# source venv/bin/activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. Run the Flask server
python app.py
```

Open your browser and visit: `http://127.0.0.1:5000`
