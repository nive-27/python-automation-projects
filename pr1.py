import openpyxl

wb=openpyxl.Workbook()
ws=wb.active

ws["A1"]="name"
ws["B1"]="city"
ws["C1"]="age"

students=[
    ["nive","chennai",17],
    ["ravi","mumbai",23],
    ["priya","delhi",19],
    ["kumar","kovai",86],
]

for i,  student in enumerate(students, start=2):
    ws["A"+str(i)]=student[0]
    ws["B"+str(i)]=student[1]
    ws["c"+str(i)]=student[2]

wb.save("myfile.xlsx")
