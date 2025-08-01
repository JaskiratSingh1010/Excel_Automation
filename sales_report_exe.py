import pandas as pd 
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font
import os
import sys

application_path = os.path.dirname(sys.executable)
input_file = os.path.join(application_path,'supermarket_sales.xlsx')
output_file = os.path.join(application_path,'Sales-Report.xlsx')

sales_df = pd.read_excel(input_file)

# Creating Pivot Table

# sales_df[['Gender','Product line','Total']]
pv = sales_df.pivot_table(index='Gender',columns='Product line',values='Total',aggfunc='sum').round(0)

pv.to_excel('Sales-Report.xlsx',sheet_name='Report',startrow=5)

# Creating Bar Chart 
wb = load_workbook('Sales-Report.xlsx')

sheet = wb['Report'] #sheet name = Report 

min_col = wb.active.min_column
max_col = wb.active.max_column
min_row = wb.active.min_row
max_row = wb.active.max_row

barchart = BarChart()
barchart.type = "col"
barchart.overlap = 0
barchart.grouping = "clustered"

data = Reference(sheet,min_col=min_col+1 ,max_col=max_col, min_row=min_row, max_row=max_row)
categories = Reference(sheet, min_col=min_col, max_col=min_col, min_row=min_row+1, max_row=max_row)

barchart.add_data(data=data, titles_from_data=True)
barchart.set_categories(categories)

sheet.add_chart(barchart,"B12")

barchart.title = "Sales By Product Line"
barchart.style = 10
wb.save(filename="Sales-Report.xlsx")



# Applying Formulas and Formating Cells
wb = load_workbook('Sales-Report.xlsx')

sheet = wb['Report']

min_col = wb.active.min_column
max_col = wb.active.max_column
min_row = wb.active.min_row
max_row = wb.active.max_row

# get_column_letter(i) this will return the letter based on the numbers 

sheet['B2'] = 'Sales Pivot'
sheet['B3'] = 'for the month of JUNE'
sheet['B2'].font = Font('Times New Roman',size=25,bold=True)
sheet['B3'].font = Font('Times New Roman',size=15,bold=True)

sheet['A9'] = 'Total'

for i in range(min_col+1,max_col+1):
    letter = get_column_letter(i)
    sheet[f'{letter}{max_row+1}'] = f"=SUM({letter}{min_row+1}:{letter}{max_row})"
    

wb.save(filename=output_file)