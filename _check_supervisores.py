"""Script auxiliar: encontra o nome mais próximo no BASE USUARIOS para cada supervisor."""
import pandas as pd
import difflib

supervisores = [
    "CLAUDIO NEY",
    "FABIO SEVERIO DA SILVA",
    "GABRIEL POLLETO",
    "GILMAR TEIXEIRA DA SILVA",
    "LUCILENE SANCHES",
    "MARCOS VINICIUS OLIVEIRA",
    "PEDRO HENRIQUE",
    "RICARDO NEVES",
]

df = pd.read_excel("BASE USUARIOS.xlsx", engine="openpyxl", usecols=["Codigo", "Nome", "Status"])
df = df[df["Nome"].notna() & df["Codigo"].notna()].copy()
df["NomeUp"] = df["Nome"].str.strip().str.upper()
nomes_todos = df["NomeUp"].tolist()

for s in supervisores:
    matches = difflib.get_close_matches(s, nomes_todos, n=3, cutoff=0.4)
    print(f"\n--- {s} ---")
    for m in matches:
        row = df[df["NomeUp"] == m].iloc[0]
        cod  = row["Codigo"]
        nome = row["Nome"]
        stat = row["Status"]
        print(f"  [{cod}]  {nome}  ({stat})")
    if not matches:
        print("  (sem sugestao)")
