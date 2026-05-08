from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference

wb = load_workbook("pivot.xlsx")
sheet = wb["Relatorio"]

print(sheet)

min_row = wb.active.min_row
min_column = wb.active.min_column
max_column = wb.active.max_column
max_row = wb.active.max_row

BarChart = BarChart()

data = Reference(
    sheet,
    min_col=min_column + 1,
    max_col=max_column,
    min_row=min_row,
    max_row=max_row
)

categories = Reference(
    sheet,
    min_col=min_column,
    max_col=min_column,
    min_row=min_row + 1,
    max_row=max_row
)

BarChart.add_data(data, titles_from_data=True)
BarChart.set_categories(categories)

sheet.add_chart(BarChart, "B10")
BarChart.title = "Vendas por Fabricantes"
BarChart.style = 2

wb.save("BarChart.xlsx")