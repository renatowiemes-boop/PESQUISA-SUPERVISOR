"""Verifica todos os registros de uma loja+promotor específico na saída."""
import pandas as pd

df = pd.read_excel("IMPORTACAO_PESQUISA.xlsx", sheet_name="BASE MATRIZ", engine="openpyxl")

# Filtra loja 6829 e promotor 4417
filtro = df[(df["COD. LOJA"] == 6829) & (df["COD. PROMOTOR"] == 4417)]
print(f"Loja 6829 / Promotor 4417: {len(filtro)} registros")
print(filtro[["COD. ROTEIRO","INÍCIO","COD. LOJA","COD. FAMÍLIA","COD. PROMOTOR","CÓD. TAREFA PERSONALIZADA"]].to_string(index=False))

print()

# Mostra TODOS os registros da loja 6829 independente do promotor
filtro2 = df[df["COD. LOJA"] == 6829]
print(f"\nTodos os registros da loja 6829: {len(filtro2)}")
print(filtro2[["COD. ROTEIRO","INÍCIO","COD. LOJA","COD. FAMÍLIA","COD. PROMOTOR","CÓD. TAREFA PERSONALIZADA"]].to_string(index=False))
