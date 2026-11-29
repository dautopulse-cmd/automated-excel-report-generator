import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font

#Extracting the clean and concise table

df= pd.read_excel('Financial Sample.xlsx')

df=df[['Segment', 'Country', 'Profit']]

pivot_table=df.pivot_table(index='Segment',columns='Country', values='Profit', aggfunc='sum').round(0)

pivot_table.to_excel('pivot_table.xlsx', sheet_name='Report', startrow=4)

#Convert the extracted table into charts

wb = load_workbook('pivot_table.xlsx')
sheet = wb['Report']

min_column = wb.active.min_column
max_column = wb.active.max_column
min_row = wb.active.min_row
max_row = wb.active.max_row

barchart = BarChart()

data = Reference(sheet, min_col=min_column+1, max_col=max_column, min_row=min_row, max_row=max_row)
categories = Reference(sheet, min_col=min_column, max_col=min_column, min_row=min_row+1, max_row=max_row)

barchart.add_data(data, titles_from_data=True)
barchart.set_categories(categories)

sheet.add_chart(barchart, "B12")
barchart.title = "Profit by Segment & Country"
barchart.style = 5

barchart.x_axis.delete = False
barchart.y_axis.delete = False

for i in range(min_column+1, max_column+1):
    letter = get_column_letter(i)
    sheet[f'{letter}{max_row+1}'] = f'=SUM({letter}{min_row+1}:{letter}{max_row})'
    sheet[f'{letter}{max_row+1}'].style = 'Currency'

sheet['A1'] = 'Financial Report'
sheet['A2'] = 'November'
sheet['A1'].font = Font('Arial', bold=True, size=20)
sheet['A2'].font = Font('Arial', bold=True, size=10)

for i in range(min_column, max_column+1):
    letter = get_column_letter(i)
    sheet.column_dimensions[letter].width = 22

wb.save('report_November.xlsx')
