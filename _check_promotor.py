"""Verifica todos os registros de um promotor específico na saída."""
import pandas as pd

df = pd.read_excel("IMPORTACAO_PESQUISA.xlsx", sheet_name="BASE MATRIZ", engine="openpyxl")

filtro = df[df["COD. PROMOTOR"] == 5059]
print(f"Promotor 5059: {len(filtro)} registros")
print(filtro[["COD. ROTEIRO","INÍCIO","COD. LOJA","COD. FAMÍLIA","COD. PROMOTOR","CÓD. TAREFA PERSONALIZADA"]].to_string(index=False))

print()
print("Por loja e tarefa:")
resumo = filtro.groupby(["COD. LOJA","CÓD. TAREFA PERSONALIZADA"]).size().reset_index(name="qtd")
print(resumo.to_string(index=False))
