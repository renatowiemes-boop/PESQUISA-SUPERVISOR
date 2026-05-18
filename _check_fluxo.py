"""Diagnóstico: rastreia o fluxo CodLoja → Marca → Codigo."""
import pandas as pd
import warnings

# Passo 1: Lojas da BASE LOJA PERFEITA
with warnings.catch_warnings():
    warnings.simplefilter("ignore")
    xl = pd.ExcelFile("BASE LOJA PERFEITA.xlsm", engine="openpyxl")
    df_lp = pd.read_excel(xl, sheet_name="GILMAR TEIXEIRA DA SILVA", engine="openpyxl")

lojas_lp = pd.to_numeric(df_lp["CODIGO LOJA"], errors="coerce").dropna().astype(int).unique()[:5]
print("Lojas (amostra BASE LOJA PERFEITA):", lojas_lp.tolist())

# Passo 2: Colunas disponíveis na MATRIZ
df_mtz = pd.read_excel("MATRIZ.xlsx", sheet_name="Base Matriz", header=2, engine="openpyxl")
print("\nColunas MATRIZ:", df_mtz.columns.tolist())
df_mtz["CodLoja"] = pd.to_numeric(df_mtz["CodLoja"], errors="coerce")

for loja in lojas_lp[:3]:
    linha = df_mtz[df_mtz["CodLoja"] == loja].head(2)
    print(f"\n  Loja {loja}:")
    print(linha.to_string(index=False))

# Passo 3: Codigo das marcas no COD MARCA
df_cm = pd.read_excel("COD MARCA.xlsx", engine="openpyxl")
print("\nColunas COD MARCA:", df_cm.columns.tolist())

for loja in lojas_lp[:2]:
    marcas = df_mtz[df_mtz["CodLoja"] == loja]["Marca"].dropna().tolist()
    for m in marcas[:3]:
        cod = df_cm[df_cm["Marca"] == m]["Codigo"].values
        print(f'  Marca "{m}" -> Codigo: {cod}')
