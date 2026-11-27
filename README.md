# Monthly Expenses Tracker & Analysis

A structured personal finance exercise using Microsoft Excel to organize, calculate, and analyze monthly spending habits across core household categories (`Utilities`, `Groceries`, `Entertainment`, and `Transit`).

---

## Project Overview

In this exercise, raw transaction data containing `Date`, `Category`, and `Amount` columns was imported into an Excel workbook (`monthly-expenses.xlsx`) to track spending behavior and automate key financial metrics. 

Using built-in Excel formulas and relative/absolute cell referencing, the workbook calculates:
* **Total Amount Spent** (`SUM`)
* **Average Expenditure** (`AVERAGE`)
* **Maximum & Minimum Transactions** (`MAX` / `MIN`)
* **Sales Tax Owed per Transaction** (calculated dynamically using an `8%` (`0.08`) tax rate)

---

## Key Findings

* **Largest Single Transaction:** **$145.00** under the **Utilities** category.
* **Methodology:** Identified using the `=MAX(C2:C11)` formula across the transaction amount column to pinpoint the highest single outflow in the dataset.

---

## Repository Structure

```text
├── monthly-expenses.xlsx   # Main Excel workbook containing raw data and financial formulas
└── README.md               # Project documentation, methodology, and key takeaways