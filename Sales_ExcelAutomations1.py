from openpyxl import load_workbook
from win32com.client import Dispatch
import os

workbook=load_workbook("Product-Sales-Region.xlsx")
sheet=workbook.active

# Total Sales Calculation
for row in range(2, sheet.max_row + 1):
    price = sheet[f"C{row}"].value
    quantity = sheet[f"B{row}"].value
    discount = sheet[f"D{row}"].value
    gross_sales = int(price) * int(quantity)
    total_sales = gross_sales - (gross_sales * int(discount) / 100)
    sheet[f"E{row}"] = total_sales

# Save Workbook
workbook.save("Product-Sales-Region.xlsx")

# ----------------------------
# Open Excel and AutoFit Columns
# ----------------------------
excel = Dispatch("Excel.Application")
excel.Visible = True

file_path = os.path.abspath("Product-Sales-Region.xlsx")

# Open workbook in Microsoft Excel
workbook = excel.Workbooks.Open(file_path)

# Select worksheet
worksheet = workbook.Worksheets(1)

# AutoFit all columns
worksheet.Columns.AutoFit()

# Save changes
workbook.Save()

workbook.Close()
excel.Quit()