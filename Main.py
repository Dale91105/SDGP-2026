
import openpyxl

workbook = openpyxl.load_workbook("data/TableA.xlsx")

sheet = workbook.active

for row in sheet.iter_rows(values_only=True):
    print(row)

