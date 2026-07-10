# 📊 Excel Sales Automation with Python

## Project Description

This project demonstrates how to automate Microsoft Excel using Python.
It loads an existing sales dataset, calculates **Total Sales** for each
product using **Quantity**, **Unit Price**, and **Discount**, updates
the workbook, and opens Microsoft Excel to automatically
**AutoFit** all columns.

## ✨ Features

-   Load an existing Excel workbook
-   Read product sales data
-   Calculate Total Sales automatically
-   Apply discounts in the sales calculation
-   Write results back to Excel
-   Open Microsoft Excel automatically
-   AutoFit all columns using `pywin32`
-   And After all the updates closes the Excel

## 🛠 Technologies Used

-   Python 3.12
-   openpyxl
-   pywin32

## 📁 Project Structure

``` text
Excel-Sales-Automation/
├── Sales_ExcelAutomations.py
├── Product-Sales-Region.xlsx
├── requirements.txt
└── README.md
```

## 🚀 Installation

``` bash

pip install -r requirements.txt
```

## ▶️ Usage

``` bash

python Sales_ExcelAutomations.py
```

## 📈 Output

The script:
1. Opens an existing Excel workbook.
2. Calculates Total Sales for each product.
3. Updates the worksheet. 
4. Saves the workbook.
5. Opens Microsoft Excel. 
6. AutoFits all columns.
7. Closes Microsoft Excel

## 📚 Skills Demonstrated

-   Excel Automation using Python