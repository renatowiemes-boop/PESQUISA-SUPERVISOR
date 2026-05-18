import pandas as pd, warnings

with warnings.catch_warnings():
    warnings.simplefilter("ignore")
    df_lp = pd.read_excel("BASE LOJA PERFEITA.xlsm", sheet_name="GILMAR TEIXEIRA DA SILVA", engine="openpyxl")

amostra = df_lp[["NOME USUARIO", "CODIGO USUARIO"]].dropna().drop_duplicates().head(8)
print("=== BASE LOJA PERFEITA (aba GILMAR) ===")
print(amostra.to_string(index=False))

df_bu = pd.read_excel("BASE USUARIOS.xlsx", engine="openpyxl", usecols=["Codigo", "Nome", "Status"])
df_bu["NomeUp"] = df_bu["Nome"].str.strip().str.upper()
print()
print("=== Comparação de códigos ===")
for _, r in amostra.iterrows():
    nome = str(r["NOME USUARIO"]).strip().upper()
    cod_lp = int(r["CODIGO USUARIO"])
    match = df_bu[df_bu["NomeUp"] == nome][["Codigo", "Nome"]].head(1)
    if not match.empty:
        cod_bu = match.iloc[0]["Codigo"]
        igual = "OK" if str(cod_lp) == str(cod_bu) else "DIFERENTE"
        print(nome, ":", "LP=", cod_lp, "| BU=", cod_bu, "|", igual)
    else:
        print(nome, ": LP=", cod_lp, "| BU= NAO ENCONTRADO")
