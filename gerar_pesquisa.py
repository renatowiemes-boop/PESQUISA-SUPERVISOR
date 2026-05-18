"""
Gerador de Planilha de Importação — Pesquisa Supervisor
========================================================
Lê PESQUISA SUPERVISOR.xlsx, cruza com MATRIZ.xlsx e COD MARCA.xlsx
e gera o arquivo de importação no layout exato de BASE MODELO.xlsx.

Tipos de registro gerados por linha da PESQUISA SUPERVISOR:
  - Registro Supervisão Loja     → COD. ROTEIRO 189531, COD. FAMÍLIA 4281
  - Registro Supervisão Promotor → COD. ROTEIRO 189533, COD. FAMÍLIA 4281
  - Registro Supervisão Marca    → COD. ROTEIRO 189532, COD. FAMÍLIA = código da marca
    (um por marca encontrada na MATRIZ para aquela loja)
"""

import sys
import shutil
import warnings
from pathlib import Path
from datetime import datetime

import pandas as pd
import openpyxl
from openpyxl.styles import Border, Side

# ──────────────────────────────────────────────────────────────────────────────
# CAMINHOS DOS ARQUIVOS
# ──────────────────────────────────────────────────────────────────────────────
BASE_DIR = Path(__file__).parent

ARQUIVO_PESQUISA       = BASE_DIR / "PESQUISA SUPERVISOR.xlsx"
ARQUIVO_LOJA_PERFEITA  = BASE_DIR / "BASE LOJA PERFEITA.xlsm"
ARQUIVO_MATRIZ         = BASE_DIR / "MATRIZ.xlsx"
ARQUIVO_BASE_MODELO    = BASE_DIR / "BASE MODELO.xlsx"
ARQUIVO_COD_MARCA      = BASE_DIR / "COD MARCA.xlsx"
ARQUIVO_USUARIOS       = BASE_DIR / "BASE USUARIOS.xlsx"
ARQUIVO_SAIDA          = BASE_DIR / "IMPORTACAO_PESQUISA.xlsx"

# ──────────────────────────────────────────────────────────────────────────────
# CONSTANTES DO SISTEMA
# ──────────────────────────────────────────────────────────────────────────────
COD_FAMILIA_LOJA_PERFEITA = 4281

# Identificadores internos dos tipos de registro (usados em CÓD. TAREFA PERSONALIZADA)
COD_TAREFA_LOJA      = 189531
COD_TAREFA_PROMOTOR  = 189533
COD_TAREFA_MARCA     = 189532

# Valores padrão fixos para todas as colunas estáticas
DEFAULTS = {
    "COD. SUBCATEGORIA":        0,
    "EXECUÇÃO OBRIGATÓRIA":     "não",
    "PESQUISA POR PRODUTO":     "não",
    "EXECUÇÃO PARALELA":        "não",
    "TEMPO EXECUÇÃO":           0,
    "TIPO AGENDAMENTO":         "Semanal",
    "PRIMEIRO DIA OBRIGATÓRIO": "Não",
    "TIPO TAREFA":              "Tarefa personalizada",
    "PORCENTAGEM TIRA-TEIMA":   0,
    "PORCENTAGEM REFAZER":      0,
    "ORDEM EXECUÇÃO ROTEIRO":   0,
    "ORDEM EXECUÇÃO CLIENTE":   0,
}

# Mapeamento: índice weekday() do Python → coluna de dia na planilha
# Python: Monday=0 … Sunday=6
DIAS_SEMANA = ["SEG", "TER", "QUA", "QUI", "SEX", "SÁB", "DOM"]

# De-para explícito para nomes de abas com grafia diferente do BASE USUARIOS
# Chave: nome da aba (UPPER); Valor: nome exato no BASE USUARIOS (UPPER)
MAPA_NOMES_SUPERVISOR: dict[str, str] = {
    "GABRIEL POLLETO": "GABRIEL POLETTO TAVARES",
    "MARCOS VINICIUS OLIVEIRA": "MARCOS VINICIUS DE OLIVEIRA DOS SANTOS",
}

# Colunas exatas do template, na ordem certa
COLUNAS_SAIDA = [
    "COD. ROTEIRO",
    "INÍCIO",
    "TÉRMINO",
    "COD. LOJA",
    "COD. FAMÍLIA",
    "COD. SUBCATEGORIA",
    "COD. PROMOTOR",
    "EXECUÇÃO OBRIGATÓRIA",
    "PESQUISA POR PRODUTO",
    "EXECUÇÃO PARALELA",
    "TEMPO EXECUÇÃO",
    "TIPO AGENDAMENTO",
    "PRIMEIRO DIA OBRIGATÓRIO",
    "SEG", "TER", "QUA", "QUI", "SEX", "SÁB", "DOM",
    "TIPO TAREFA",
    "CÓD. TAREFA PERSONALIZADA",
    "PORCENTAGEM TIRA-TEIMA",
    "PORCENTAGEM REFAZER",
    "ORDEM EXECUÇÃO ROTEIRO",
    "ORDEM EXECUÇÃO CLIENTE",
]


# ──────────────────────────────────────────────────────────────────────────────
# CARREGAMENTO DE DADOS
# ──────────────────────────────────────────────────────────────────────────────

# Colunas obrigatórias em qualquer fonte de dados de supervisão
_COLUNAS_FONTE = {
    "NOME USUARIO", "CODIGO USUARIO",
    "DATA DE ROTEIRO", "TAREFA", "CODIGO TAREFA", "CODIGO LOJA",
}


def _normalizar_fonte(df: pd.DataFrame, origem: str) -> pd.DataFrame:
    """Valida colunas, converte tipos e remove linhas com data inválida."""
    faltando = _COLUNAS_FONTE - set(df.columns)
    if faltando:
        raise ValueError(f"{origem}: colunas ausentes → {faltando}")

    df = df.copy()
    df["CODIGO LOJA"]    = pd.to_numeric(df["CODIGO LOJA"],    errors="coerce")
    df["CODIGO USUARIO"] = pd.to_numeric(df["CODIGO USUARIO"], errors="coerce")
    df["DATA DE ROTEIRO"] = pd.to_datetime(df["DATA DE ROTEIRO"], errors="coerce")

    invalidas = df["DATA DE ROTEIRO"].isna().sum()
    if invalidas:
        print(f"  [AVISO] {origem}: {invalidas} linha(s) com DATA DE ROTEIRO inválida ignoradas.")
    return df[df["DATA DE ROTEIRO"].notna()].reset_index(drop=True)


def carregar_pesquisa() -> pd.DataFrame:
    """Lê PESQUISA SUPERVISOR.xlsx (aba única). Retorna DataFrame vazio se o arquivo
    não existir ou estiver vazio."""
    if not ARQUIVO_PESQUISA.exists() or ARQUIVO_PESQUISA.stat().st_size == 0:
        print("  PESQUISA SUPERVISOR.xlsx ausente ou vazio — ignorado.")
        return pd.DataFrame(columns=list(_COLUNAS_FONTE))

    df = pd.read_excel(ARQUIVO_PESQUISA, engine="openpyxl")
    if df.empty:
        return pd.DataFrame(columns=list(_COLUNAS_FONTE))

    df = _normalizar_fonte(df, "PESQUISA SUPERVISOR")
    print(f"  PESQUISA SUPERVISOR: {len(df)} linhas carregadas")
    return df


def carregar_base_loja_perfeita() -> pd.DataFrame:
    """Lê todas as abas de supervisores de BASE LOJA PERFEITA.xlsm e combina em
    um único DataFrame."""
    if not ARQUIVO_LOJA_PERFEITA.exists():
        print("  BASE LOJA PERFEITA.xlsm ausente — ignorado.")
        return pd.DataFrame(columns=list(_COLUNAS_FONTE))

    xl = pd.ExcelFile(ARQUIVO_LOJA_PERFEITA, engine="openpyxl")
    frames: list[pd.DataFrame] = []

    for aba in xl.sheet_names:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            df_aba = pd.read_excel(xl, sheet_name=aba, engine="openpyxl")
        # Considera apenas abas que possuem as colunas esperadas (ignora cods_tarefas etc.)
        if not _COLUNAS_FONTE.issubset(set(df_aba.columns)):
            continue
        df_aba = _normalizar_fonte(df_aba, f"BASE LOJA PERFEITA / {aba}")
        if not df_aba.empty:
            df_aba["NOME SUPERVISOR"] = aba  # nome da aba = nome do supervisor
            frames.append(df_aba)
            print(f"  Aba '{aba}': {len(df_aba)} linhas")

    if not frames:
        return pd.DataFrame(columns=list(_COLUNAS_FONTE))

    df_total = pd.concat(frames, ignore_index=True)
    print(f"  BASE LOJA PERFEITA total: {len(df_total)} linhas combinadas")
    return df_total


def carregar_marcas_por_loja() -> dict[int, list[str]]:
    """Retorna dict {cod_loja: [marca1, marca2, ...]} da aba 'Base Matriz'."""
    if not ARQUIVO_MATRIZ.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {ARQUIVO_MATRIZ}")

    # Cabeçalho real está na linha índice 0 (1ª linha física)
    df = pd.read_excel(
        ARQUIVO_MATRIZ, sheet_name="Base Matriz", header=0, engine="openpyxl"
    )
    df["CodLoja"] = pd.to_numeric(df["CodLoja"], errors="coerce")
    df = df[df["CodLoja"].notna() & df["Marca"].notna()].copy()

    marcas: dict[int, list[str]] = {}
    for cod_loja, grupo in df.groupby("CodLoja"):
        marcas[int(cod_loja)] = grupo["Marca"].dropna().unique().tolist()

    print(f"  Matriz carregada: {len(marcas)} lojas distintas")
    return marcas


def carregar_cod_marcas() -> dict[str, int]:
    """Retorna dict {nome_marca: codigo} de COD MARCA.xlsx."""
    if not ARQUIVO_COD_MARCA.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {ARQUIVO_COD_MARCA}")

    df = pd.read_excel(ARQUIVO_COD_MARCA, engine="openpyxl")
    df = df[df["Marca"].notna() & df["Codigo"].notna()].copy()

    mapa: dict[str, int] = {}
    for _, row in df.iterrows():
        mapa[str(row["Marca"]).strip()] = int(row["Codigo"])

    print(f"  Cod. Marcas carregado: {len(mapa)} marcas mapeadas")
    return mapa


def carregar_cod_usuarios() -> dict[str, int]:
    """Retorna dict {nome_usuario: codigo} de BASE USUARIOS.xlsx.

    Quando um nome possui registros Ativo e Inativo, prefere o Ativo.
    Quando há duplicatas com mesmo status, usa o primeiro encontrado.
    """
    if not ARQUIVO_USUARIOS.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {ARQUIVO_USUARIOS}")

    df = pd.read_excel(ARQUIVO_USUARIOS, engine="openpyxl",
                       usecols=["Codigo", "Nome", "Status"])
    df = df[df["Nome"].notna() & df["Codigo"].notna()].copy()
    df["Nome"] = df["Nome"].str.strip().str.upper()

    # Ordena: Ativo primeiro, para que keep='first' preserve o ativo
    df["_ordem"] = df["Status"].apply(lambda s: 0 if str(s).strip().lower() == "ativo" else 1)
    df = df.sort_values("_ordem").drop_duplicates(subset="Nome", keep="first")

    mapa: dict[str, int] = {}
    lista: list[tuple[str, int]] = []
    for _, row in df.iterrows():
        try:
            cod = int(row["Codigo"])
            mapa[row["Nome"]] = cod
            lista.append((row["Nome"], cod))
        except (ValueError, TypeError):
            pass  # Codigos como CPF formatado são ignorados

    print(f"  Usuários carregados: {len(mapa)} nomes mapeados")
    return mapa, lista


# ──────────────────────────────────────────────────────────────────────────────
# LÓGICA DE GERAÇÃO DOS REGISTROS
# ──────────────────────────────────────────────────────────────────────────────

def _buscar_cod_usuario(
    nome_aba: str,
    cod_usuarios: dict[str, int],
    usuarios_lista: list[tuple[str, int]],
) -> int | None:
    """Resolve o código do supervisor em 4 tentativas:
    1. De-para explícito (MAPA_NOMES_SUPERVISOR)
    2. Match exato
    3. Prefixo: o nome da aba é o início do nome completo no BASE USUARIOS
    4. Palavras: todas as palavras do nome da aba estão contidas no nome completo
    A lista já está ordenada com Ativo primeiro.
    """
    nome = MAPA_NOMES_SUPERVISOR.get(nome_aba, nome_aba)

    # 1+2. De-para e exato
    cod = cod_usuarios.get(nome)
    if cod is not None:
        return cod

    # 3. Prefixo
    prefixo = nome + " "
    for n, c in usuarios_lista:
        if n.startswith(prefixo):
            return c

    # 4. Todas as palavras contidas
    palavras = set(nome.split())
    for n, c in usuarios_lista:
        if palavras.issubset(set(n.split())):
            return c

    return None


def _dia_semana(data: datetime) -> dict:
    """Retorna dict com 1 no dia da semana correspondente e None nos demais."""
    idx = data.weekday()  # Monday=0 … Sunday=6
    return {col: (1 if i == idx else None) for i, col in enumerate(DIAS_SEMANA)}


def _base_registro(
    row: pd.Series,
    cod_tarefa_tipo: int,
    cod_familia: int,
    cod_promotor: int,
) -> dict:
    """Monta os campos comuns a qualquer tipo de registro.
    COD. ROTEIRO será preenchido com numeração sequencial após montagem.
    """
    hoje = datetime.today()              # data de INÍCIO e TÉRMINO
    data_roteiro: datetime = row["DATA DE ROTEIRO"]  # dia da semana vem daqui

    registro = {
        "COD. ROTEIRO":            None,   # preenchido sequencialmente depois
        "INÍCIO":                  hoje.date(),
        "TÉRMINO":                 hoje.date(),
        "COD. LOJA":               int(row["CODIGO LOJA"]),
        "COD. FAMÍLIA":            cod_familia,
        "COD. PROMOTOR":           cod_promotor,
        "CÓD. TAREFA PERSONALIZADA": cod_tarefa_tipo,
    }
    registro.update(DEFAULTS)
    registro.update(_dia_semana(data_roteiro))
    return registro


def criar_registro_loja(row: pd.Series, cod_promotor: int) -> dict:
    return _base_registro(row, COD_TAREFA_LOJA, COD_FAMILIA_LOJA_PERFEITA, cod_promotor)


def criar_registro_promotor(row: pd.Series, cod_promotor: int) -> dict:
    return _base_registro(row, COD_TAREFA_PROMOTOR, COD_FAMILIA_LOJA_PERFEITA, cod_promotor)


def criar_registro_marca(row: pd.Series, cod_familia_marca: int, cod_promotor: int) -> dict:
    return _base_registro(row, COD_TAREFA_MARCA, cod_familia_marca, cod_promotor)


# ──────────────────────────────────────────────────────────────────────────────
# GERAÇÃO DO DATAFRAME FINAL
# ──────────────────────────────────────────────────────────────────────────────

def gerar_importacao(
    df_pesquisa: pd.DataFrame,
    marcas_por_loja: dict[int, list[str]],
    cod_marcas: dict[str, int],
    cod_usuarios: dict[str, int],
    usuarios_lista: list[tuple[str, int]],
) -> pd.DataFrame:
    """
    Para cada linha da pesquisa gera:
      - 1 Registro Supervisão Loja
      - 1 Registro Supervisão Promotor
      - N Registros Supervisão Marca (um por marca encontrada na MATRIZ)
    COD. PROMOTOR é resolvido pelo nome do usuário via BASE USUARIOS.
    """
    registros: list[dict] = []
    lojas_sem_marca: set[int] = set()
    marcas_sem_codigo: set[str] = set()
    usuarios_nao_encontrados: set[str] = set()

    # Remove linhas com campos obrigatórios ausentes
    campos_obrigatorios = ["CODIGO LOJA", "NOME USUARIO", "DATA DE ROTEIRO", "CODIGO TAREFA"]
    df_valido = df_pesquisa.dropna(subset=campos_obrigatorios).copy()
    ignoradas = len(df_pesquisa) - len(df_valido)
    if ignoradas:
        print(f"  [AVISO] {ignoradas} linha(s) ignoradas por campos obrigatórios ausentes.")

    for _, row in df_valido.iterrows():
        cod_loja = int(row["CODIGO LOJA"])

        # Para registros da BASE LOJA PERFEITA o supervisor é o nome da aba;
        # para PESQUISA SUPERVISOR usa-se o próprio NOME USUARIO.
        nome_supervisor = row.get("NOME SUPERVISOR")
        if pd.notna(nome_supervisor) and str(nome_supervisor).strip():
            nome_lookup = str(nome_supervisor).strip().upper()
        else:
            nome_lookup = str(row["NOME USUARIO"]).strip().upper()

        # Resolve COD. PROMOTOR via BASE USUARIOS (exato → prefixo → palavras)
        cod_promotor = _buscar_cod_usuario(nome_lookup, cod_usuarios, usuarios_lista)
        if cod_promotor is None:
            usuarios_nao_encontrados.add(nome_lookup)
            continue

        # ── Supervisão Loja e Promotor (sempre gerados)
        registros.append(criar_registro_loja(row, cod_promotor))
        registros.append(criar_registro_promotor(row, cod_promotor))

        # ── Supervisão Marca (uma por marca da loja na MATRIZ)
        marcas = marcas_por_loja.get(cod_loja)
        if not marcas:
            lojas_sem_marca.add(cod_loja)
            continue

        for marca in marcas:
            cod_familia = cod_marcas.get(marca.strip())
            if cod_familia is None:
                marcas_sem_codigo.add(marca)
                continue
            registros.append(criar_registro_marca(row, cod_familia, cod_promotor))

    # Avisos de inconsistências
    if usuarios_nao_encontrados:
        print(
            f"  [AVISO] {len(usuarios_nao_encontrados)} usuário(s) não encontrados em "
            f"BASE USUARIOS (linhas ignoradas): {sorted(usuarios_nao_encontrados)}"
        )
    if lojas_sem_marca:
        print(
            f"  [AVISO] {len(lojas_sem_marca)} loja(s) sem marcas na MATRIZ "
            f"(registros Loja/Promotor foram criados): {sorted(lojas_sem_marca)}"
        )
    if marcas_sem_codigo:
        print(
            f"  [AVISO] {len(marcas_sem_codigo)} marca(s) sem código em COD MARCA.xlsx "
            f"(registros Supervisão Marca ignorados): {sorted(marcas_sem_codigo)}"
        )

    df_resultado = pd.DataFrame(registros, columns=COLUNAS_SAIDA)

    # Remove duplicatas: mesma loja + promotor + família + tarefa (resultado de datas repetidas)
    antes = len(df_resultado)
    df_resultado = df_resultado.drop_duplicates(
        subset=["COD. LOJA", "COD. PROMOTOR", "COD. FAMÍLIA", "CÓD. TAREFA PERSONALIZADA"]
    ).reset_index(drop=True)
    removidas = antes - len(df_resultado)
    if removidas:
        print(f"  {removidas} linha(s) duplicadas removidas.")

    # Numeração sequencial: 1, 2, 3, ...
    df_resultado["COD. ROTEIRO"] = range(1, len(df_resultado) + 1)

    print(f"  Total de registros gerados: {len(df_resultado)}")
    return df_resultado


# ──────────────────────────────────────────────────────────────────────────────
# GRAVAÇÃO DO ARQUIVO DE SAÍDA
# ──────────────────────────────────────────────────────────────────────────────

def salvar_resultado(df: pd.DataFrame) -> None:
    """
    Copia BASE MODELO.xlsx como base, substitui os dados da aba 'BASE MATRIZ'
    preservando o cabeçalho e a formatação do template.
    """
    if not ARQUIVO_BASE_MODELO.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {ARQUIVO_BASE_MODELO}")

    # Copia o template para não modificar o original
    try:
        shutil.copy2(ARQUIVO_BASE_MODELO, ARQUIVO_SAIDA)
    except PermissionError:
        raise PermissionError(
            f"Não foi possível gravar '{ARQUIVO_SAIDA.name}'. "
            "Feche o arquivo no Excel e tente novamente."
        )

    wb = openpyxl.load_workbook(ARQUIVO_SAIDA)
    ws = wb["BASE MATRIZ"]

    # Remove todas as linhas de dados (mantém apenas o cabeçalho na linha 1)
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    # Descobre a ordem das colunas pelo cabeçalho do template
    header_template = [cell.value for cell in ws[1]]
    col_index = {nome: idx + 1 for idx, nome in enumerate(header_template) if nome}

    # Colunas que devem ter formatação de data
    colunas_data = {"INÍCIO", "TÉRMINO"}
    formato_data = "dd/mm/yyyy"

    # Borda fina usada em todas as células de dados
    borda_dados = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    num_colunas = len(col_index)

    # Escreve cada linha do DataFrame na planilha
    for row_idx, (_, row) in enumerate(df.iterrows(), start=2):
        for col_nome, col_pos in col_index.items():
            valor = row.get(col_nome)
            # Converte NaN/None para None (célula vazia)
            if pd.isna(valor) if not isinstance(valor, (str, datetime)) else False:
                valor = None
            # Garante que datas sejam gravadas como datetime (não date)
            if col_nome in colunas_data and isinstance(valor, __import__("datetime").date):
                valor = datetime(valor.year, valor.month, valor.day)
            cell = ws.cell(row=row_idx, column=col_pos, value=valor)
            if valor is not None:
                cell.border = borda_dados
            if col_nome in colunas_data and valor is not None:
                cell.number_format = formato_data

    wb.save(ARQUIVO_SAIDA)
    print(f"  Arquivo gerado: {ARQUIVO_SAIDA}")


# ──────────────────────────────────────────────────────────────────────────────
# PONTO DE ENTRADA
# ──────────────────────────────────────────────────────────────────────────────

def main() -> None:
    print("=" * 60)
    print("Gerador de Planilha de Importação — Pesquisa Supervisor")
    print("=" * 60)

    try:
        print("\n[1/4] Carregando dados de entrada...")
        df_pesquisa      = carregar_pesquisa()
        df_loja_perfeita = carregar_base_loja_perfeita()

        # Combina as duas fontes e elimina duplicatas exatas
        # NOME SUPERVISOR entra na chave para preservar um registro por supervisor:
        # o mesmo atendimento em abas de supervisores diferentes gera 3 pesquisas cada.
        df_entrada = pd.concat([df_pesquisa, df_loja_perfeita], ignore_index=True)
        df_entrada = df_entrada.drop_duplicates(
            subset=["NOME SUPERVISOR", "NOME USUARIO", "DATA DE ROTEIRO", "CODIGO LOJA", "CODIGO TAREFA"]
        ).reset_index(drop=True)
        print(f"  Total combinado: {len(df_entrada)} linhas")

        if df_entrada.empty:
            print("\n[ERRO] Nenhum dado de entrada encontrado.", file=sys.stderr)
            sys.exit(1)

        print("\n[2/4] Carregando MATRIZ (marcas por loja)...")
        marcas_por_loja = carregar_marcas_por_loja()

        print("\n[3/4] Carregando códigos de marcas e usuários...")
        cod_marcas = carregar_cod_marcas()
        cod_usuarios, usuarios_lista = carregar_cod_usuarios()

        print("\n[4/4] Gerando registros e salvando arquivo...")
        df_resultado = gerar_importacao(df_entrada, marcas_por_loja, cod_marcas, cod_usuarios, usuarios_lista)
        salvar_resultado(df_resultado)

    except FileNotFoundError as e:
        print(f"\n[ERRO] Arquivo ausente: {e}", file=sys.stderr)
        sys.exit(1)
    except ValueError as e:
        print(f"\n[ERRO] Dados inválidos: {e}", file=sys.stderr)
        sys.exit(1)

    print("\nConcluído com sucesso!")
    print("=" * 60)


if __name__ == "__main__":
    main()
