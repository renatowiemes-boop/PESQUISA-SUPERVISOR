"""Verifica se cada supervisor+loja+data tem os 3 tipos de registro na saída."""
import pandas as pd

df = pd.read_excel("IMPORTACAO_PESQUISA.xlsx", sheet_name="BASE MATRIZ", engine="openpyxl")
print("Colunas:", df.columns.tolist())
print(f"Total registros: {len(df)}")
print()

# Tarefas presentes
print("CÓD. TAREFA PERSONALIZADA únicos:", sorted(df["CÓD. TAREFA PERSONALIZADA"].dropna().unique().tolist()))
print()

# Conta os 3 tipos
for t in [189531, 189533, 189532]:
    qtd = len(df[df["CÓD. TAREFA PERSONALIZADA"] == t])
    print(f"  Tarefa {t}: {qtd} registros")

print()
# Amostra: pega o primeiro supervisor+loja e mostra todos os registros
amostra = df[
    (df["COD. LOJA"] == df["COD. LOJA"].iloc[0]) &
    (df["COD. PROMOTOR"] == df["COD. PROMOTOR"].iloc[0]) &
    (df["INÍCIO"] == df["INÍCIO"].iloc[0])
][["COD. ROTEIRO", "INÍCIO", "COD. LOJA", "COD. FAMÍLIA", "COD. PROMOTOR", "CÓD. TAREFA PERSONALIZADA"]]

print(f"Amostra (supervisor={df['COD. PROMOTOR'].iloc[0]}, loja={df['COD. LOJA'].iloc[0]}, data={df['INÍCIO'].iloc[0]}):")
print(amostra.to_string(index=False))
