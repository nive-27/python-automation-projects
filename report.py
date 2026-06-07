import openpyxl

wb = openpyxl.load_workbook("sales.xlsx")
ws=wb.active
sales=[]
for row in ws.iter_rows(min_row=2):
    sales.append(row[1].value)

total=sum(sales)
avg=total/len(sales)
high=max(sales)

report_ws=wb.create_sheet("report")
report_ws["A1"]="SUMMARY REPORT"
report_ws["A2"]="TOTAL SALES"
report_ws["B2"]=total
report_ws["A3"]="AVG"
report_ws["B3"]=avg
report_ws["A4"]="highst sale"
report_ws["B4"]=high 
wb.save("sales.xlsx")
print("maja report generated")
