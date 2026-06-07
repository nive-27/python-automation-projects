import openpyxl

wb = openpyxl.Workbook()
ws = wb.active

ws["A1"] = "Name"
ws["B1"] = "Mark"
ws["C1"] = "Status"


ws["A2"] = "Arrav"
ws["B2"] = 95
ws["C2"] = "Pending"

ws["A3"] = "Ravi"
ws["B3"] = 78
ws["C3"] = "Pending"

ws["A4"] = "Priya"
ws["B4"] = 88
ws["C4"] = "Pending"

wb.save("students.xlsx")
print("Done!")





