from openpyxl import load_workbook

#Le o arquivo de trabalho
wb = load_workbook("pivot.xlsx")
sheet = wb["Relatorio"]

print(sheet)

#pegando uma coluna
print(sheet["A3"].value)
print(sheet["B3"].value)

for i in range(2, 6):
    ano = sheet["A%s" %i].value
    am = sheet["B%s" %i].value
    bt  = sheet["C%s" %i].value  
    print("{0} o Astom Martin vendeu {1} e a Rolls Royce {2}".format(ano, am, bt))   
