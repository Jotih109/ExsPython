import pandas as pd

data = pd.read_excel("VendaCarros.xlsx")

#Colunas especificas
df = data[["Fabricante", "ValorVenda", "Ano"]]
print(df)

#tabele pivot
pivot_table = df.pivot_table(
    index ="Ano",
    columns="Fabricante",
    values="ValorVenda",
    aggfunc="sum"
)

print(pivot_table)

pivot_table.to_excel("pivot.xlsx", "Relatorio")
