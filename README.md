# Automated-Payroll-System-Excel
An automated salary sheet with late penalty logic and attendance tracking.
# Automated Payroll Management System (MS Excel)

## Project Overview
This project is a fully functional Salary Management Sheet designed to automate payroll processing. It calculates net salary based on attendance, late minutes, and specific company policies.

## Key Features
* **Automated Absenteeism Tracking:** Calculates total absent days from a separate attendance sheet.
* **1-Day Grace Policy:** The system automatically waives off the first absent day as per company rules.
* **Late Penalty Logic:** Calculates deductions based on a "4x penalty" rule for late minutes.
* **Error Handling:** Uses `IF` and `N()` functions to prevent `#VALUE!` errors in blank rows.

## Formulas Used
* **Absent Count:** `=MAX(0, COUNTIFS(Attendance_Range, Name, Status_Range, "") - 1)`
* **Late Deduction:** `=ROUND(Late_Minutes * Per_Minute_Salary, 2)`
* **Net Salary:** `=IF(Actual_Salary=0, "", Total_Salary - Total_Deduction)`

## How to Use
1. Enter Staff Names and Actual Salary.
2. Update the Attendance sheet (Mark absents as blank).
3. The sheet will automatically calculate the Final Payout.
