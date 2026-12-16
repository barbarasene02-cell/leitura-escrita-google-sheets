import gspread
import pandas as pd

# Conecta com a conta de serviço
gc = gspread.service_account(filename="double-nirvana-436023-v9-9b9475b67b3c.json")

# Abre a planilha (pelo nome ou use gc.open_by_url("LINK"))
planilha = gc.open("Controle de Alunos")
aba_origem = planilha.sheet1

# 1. Lê tudo para um DataFrame
df = pd.DataFrame(aba_origem.get_all_records())
print("Dados originais:")
print(df)

# 2. Filtra apenas os pendentes
pendentes = df[df["Status"].str.strip() == "Pendente"]
print("\nPendentes:")
print(pendentes)

# 3. Escreve em uma segunda aba
try:
    aba_destino = planilha.worksheet("Pendentes")
    aba_destino.clear()
except gspread.WorksheetNotFound:
    aba_destino = planilha.add_worksheet(title="Pendentes", rows=100, cols=10)

aba_destino.update([pendentes.columns.tolist()] + pendentes.values.tolist())
print("\nAba 'Pendentes' atualizada!")