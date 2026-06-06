# 🧾 Payroll Management System

A desktop-based **Payroll Management System** built with Python for Semester 1 assignment.

## 📋 Features

- **Employee Management** — Add, update, and remove employee records
- **Payslip Generation** — Auto-calculate gross pay, EPF (11%), SOCSO (0.5%), and net salary
- **Overtime Calculation** — Supports configurable overtime rates
- **Excel Integration** — Employee data and payslip records stored in `.xlsx` files
- **Dark Mode UI** — Built with `customtkinter` for a modern look

## 🖥️ Tech Stack

| Component       | Technology        |
|-----------------|-------------------|
| GUI Framework   | CustomTkinter     |
| Data Storage    | Excel (via pandas)|
| Language        | Python 3          |

## 🚀 Getting Started

### Prerequisites

```bash
pip install customtkinter pandas openpyxl
```

### Run the App

```bash
python PayrollApp.py
```

## 📁 Project Structure

```
PythonProject9/
├── PayrollApp.py          # Main application
├── employee_data.xlsx     # Employee database (auto-created)
├── payslip_data.xlsx      # Payslip records (auto-created)
├── favicon.ico            # App icon
└── output/                # Generated reports
```

## 💡 How It Works

1. **Add Employee** — Fill in ID, name, hourly rate, standard hours, and OT rate
2. **Generate Payslip** — Enter employee ID + actual hours worked; the app computes all deductions
3. **View Records** — Refresh dashboard to see all employees; open Excel files for raw data

## 📌 Notes

- Employee IDs are numeric only (leading zeros are normalized, e.g., `01` → `1`)
- EPF deduction: **11%** of gross pay
- SOCSO deduction: **0.5%** of gross pay

---
*Semester 1 Python Assignment — UTM Payroll Management System*
