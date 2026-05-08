import pandas as pd

data = pd.read_excel("VendaCarros.xlsx")

print(data)

#Ler os primeiros
print(data.head())

#Ler os ultimos
print(data.tail())

#Ler somente uma coluna e a quantidade de repetição
print(data["Fabricante"].value_counts())