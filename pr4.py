import openpyxl

wb = openpyxl.load_workbook("big_messy.xlsx")
ws = wb.active
new_wb=openpyxl.Workbook()
new_ws=new_wb.active
new_ws["A1"]="NAME"
new_ws["B1"]="MARK"
new_ws["C1"]="STATUS"
seen=[]
row_num=2
for row in ws.iter_rows(min_row=2):
    name=row[0].value.strip().title()
    mark=row[1].value
    if([name,mark]) not in seen and mark>80:
        seen.append([name,mark])
        new_ws["A"+str(row_num)]=name
        new_ws["B"+str(row_num)]=mark
        new_ws["C"+str(row_num)]="passed" 
        row_num+=1
new_wb.save("final_clean.xlsx")
print("maja file created broski") 

