import openpyxl

wb = openpyxl.load_workbook("messy.xlsx")
ws=wb.active
seen=[]
new_wb=openpyxl.Workbook()
new_ws=new_wb.active
new_ws["A1"]="NAME"
new_ws["B1"]="CITY"
row_num=2
for row in ws.iter_rows(min_row=2):
    name=row[0].value
    city=row[1].value
    if ([name,city]) not in seen:
        seen.append([name,city])
        new_ws["A"+str(row_num)]=name
        new_ws["B"+str(row_num)]=city
        row_num+=1

new_wb.save("cleaned.xlsx")
print("maja file created broski")



