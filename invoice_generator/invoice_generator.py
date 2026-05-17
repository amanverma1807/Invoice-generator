# importing required libraries
import os
from openpyxl import workbook,load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import colors,fonts,borders,PatternFill,Alignment,Side,Border,NumberFormatDescriptor
from datetime import datetime

wb = load_workbook('C:\\python projects\\invoice_generator\\input file\\item_list.xlsx')
ws = wb.active

# Inserting 2 rows 

ws.insert_rows(1, 2)
start_row = 3

# Asigning realtime day data

today = datetime.now().strftime('%d/%m/%Y')

# Asigning new headings

ws["E"+str(start_row)] = 'Total'
ws["A"+str(start_row-2)] = "Invoice generator"

# styling headings with custom font and patternfill

ws['A'+str(start_row-2)].font = fonts.Font(bold=True,color='EAEAEA')
ws["E"+str(start_row-2)] = f"Date: {today}"
ws['E'+str(start_row-2)].font = fonts.Font(bold=True,color='EAEAEA')
for i in range(1,ws.max_column+1):
    char = get_column_letter(i)
    ws[char+'1'].fill =PatternFill(start_color='36454F',end_color='36454F' ,fill_type='solid' )

# calculating total and grand total

grand_total = 0
for i in range(start_row+1,ws.max_row+1):
    Qty = ws['C'+ str(i)].value
    price = ws['D'+ str(i)].value
    total = Qty * price
    ws['E'+ str(i)] = total
    grand_total += total
    
# asigning new headings and values to cell and number formating

last_row = ws.max_row+2
ws['A'+ str(last_row)] = "Grand total"
ws['B'+ str(last_row)] = grand_total
ws['B'+ str(last_row)].number_format = '"₹"#,##,##,##,##,##0.00'

gst = (0.18*grand_total)
final_amount = grand_total+gst

ws['A'+ str(last_row+1)] = 'GST'
ws['B'+ str(last_row+1)] = gst
ws['B'+ str(last_row+1)].number_format = '"₹"#,##,##,##,##,##0.00'

ws['A'+ str(last_row+2)] = 'Final amount'
ws['B'+ str(last_row+2)] = final_amount 
ws['B'+ str(last_row+2)].number_format = '"₹"#,##,##,##,##,##0.00'

# making every 2nd row grey 

grey_fill = PatternFill(start_color='EAEAEA',end_color='EAEAEA',fill_type="solid")

for row in range(start_row-1,ws.max_row+1):
    if row % 2 == 0:
        for col in range(1,ws.max_column+1):
            ws.cell(row=row,column=col).fill = grey_fill

# styling headings in first row

for i in range(1,ws.max_column+1):
    char = get_column_letter(i)
    ws[char+str(start_row)].font = fonts.Font(bold=True,color='F5F5DC')
    ws.column_dimensions[char].width = 18
    ws[char+str(start_row)].fill =PatternFill(start_color='36454F',end_color='36454F' ,fill_type='solid' )

# styling of last three cells of first column

for i in range(last_row,last_row+3):
    ws['A'+str(i)].font = fonts.Font(bold=True,color='E9DCC9')
    ws['A'+str(i)].fill = PatternFill(start_color='483C2E',end_color='483C2E' ,fill_type='solid' )

# aligning headings in the center

for i in range(1,ws.max_column+1):
    char = get_column_letter(i)
    ws[char+str(start_row)].alignment = Alignment(horizontal = 'center', vertical = 'center')

# adding borders

thin = Side(style='thin' )
border = Border(
    left=thin,
    right=thin,
    top=thin,
    bottom=thin
)

for row in range(start_row-2,ws.max_row+1):
    for col in range(1,ws.max_column+1):
        cell = ws.cell(row=row, column=col)
        cell.border = border

# making output path

os.makedirs("C:\\python projects\\invoice_generator\\output_folder",exist_ok=True)
wb.save('C:\\python projects\\invoice_generator\\output_folder\\final_report.xlsx')