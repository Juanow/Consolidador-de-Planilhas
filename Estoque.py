"""
app_estoque.py
==============
Interface gráfica para juntar as planilhas de estoque.

Faz o trabalho de dois scripts, cada um em uma aba da janela:
  - Casa Bela -> Abreu, Bezerros, Igarassu, Nsrao   => resultado.xlsx
  - Barcelona -> Paratibe, Assistencia, Avaria      => resultado_paratibe.xlsx

Arquivos de apoio (na mesma pasta): cores.xlsx e Precos.xls

Instalação (uma vez):   pip install pandas openpyxl xlrd
Uso:                    python app_estoque.py
"""

import os
import sys
import queue
import threading
import subprocess
import warnings
from pathlib import Path
from datetime import date

import pandas as pd

# Esconde avisos secundários (ex.: arquivos .xls antigos "OLE2")
warnings.filterwarnings("ignore")

try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    from tkinter.scrolledtext import ScrolledText
except ImportError:  # Python sem tkinter
    tk = None


# ======================================================================
# CONFIGURAÇÕES
# ======================================================================
LOJAS = ["ABREU", "BEZERROS", "IGARASSU", "NSRAO"]
ARQUIVOS_PARATIBE = ["Paratibe", "Assistencia", "Deposito"]

# Nome do arquivo "geral" lido para a coluna PARATIBE da Casa Bela, e para a
# aba/arquivo da Barcelona. Trocar aqui é suficiente para apontar para outro arquivo.
ARQUIVO_GERAL_CASABELA = "Paratibe"
ARQUIVO_GERAL_BARCELONA = "Barcelona"
ARQUIVOS_BARCELONA = [ARQUIVO_GERAL_BARCELONA, "Assistencia", "Deposito"]

IDX_CODIGO = 0       # Coluna A
IDX_DESCRICAO = 2    # Coluna C
IDX_QTD_K = 10       # Coluna K
IDX_QTD_J = 9        # Coluna J (usada quando K está vazia, no Script 2)
IDX_PRECO = 4        # Coluna E do Precos.xls
IDX_CUSTO = 5        # Coluna F do Precos.xls

LIMITE_PONTA_ESTOQUE = 10

# Nomes que aparecem nas abas da janela
NOME_ABA_LOJAS = "Casa Bela"
NOME_ABA_PARATIBE = "Barcelona"

SAIDA_LOJAS = "resultado.xlsx"
SAIDA_PARATIBE = "resultado_paratibe.xlsx"
SAIDA_NAO_GERADOS = "Produtos não gerados.xlsx"

# Faixa colorida com o nome da empresa (texto, cor de fundo).
FAIXA_CASABELA = ("CASABELLA MÓVEIS", "0000FF")
FAIXA_BARCELONA = ("BARCELONA MAGAZINE", "FF0000")

MESES_PT = ["JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO", "JULHO",
            "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO"]


class ErroUsuario(Exception):
    """Erro com mensagem amigável para mostrar na tela."""


# ======================================================================
# FUNÇÕES DE APOIO (leitura e limpeza)
# ======================================================================
def achar_arquivo(pasta, base):
    """Procura 'base.xls' ou 'base.xlsx' na pasta (sem diferenciar maiúscula)."""
    try:
        nomes = os.listdir(pasta)
    except OSError:
        return None
    candidatos = []
    for nome in nomes:
        if nome.startswith("~$"):        # arquivo temporário do Excel
            continue
        p = Path(pasta) / nome
        if p.stem.lower() == base.lower() and p.suffix.lower() in (".xls", ".xlsx"):
            candidatos.append(p)
    if not candidatos:
        return None
    return max(candidatos, key=lambda p: p.stat().st_mtime)  # o mais recente


def ler_planilha(caminho):
    """Lê a planilha inteira, SEM cabeçalho (a linha 1 é dado)."""
    ext = caminho.suffix.lower()
    motores = ["xlrd", "openpyxl"] if ext == ".xls" else ["openpyxl", "xlrd"]
    ultimo_erro = None
    for motor in motores:
        try:
            if motor == "xlrd":
                with open(os.devnull, "w") as nulo:
                    try:
                        return pd.read_excel(caminho, header=None, engine="xlrd",
                                             engine_kwargs={"logfile": nulo})
                    except TypeError:  # pandas antigo, sem engine_kwargs
                        return pd.read_excel(caminho, header=None, engine="xlrd")
            return pd.read_excel(caminho, header=None, engine="openpyxl")
        except PermissionError:
            raise
        except Exception as e:  # tenta o próximo motor
            ultimo_erro = e
    raise ErroUsuario(f"Não consegui abrir '{caminho.name}'.\nMotivo: {ultimo_erro}")


def txt(v):
    """Qualquer valor -> texto limpo. Vazio vira ''. 4919.0 vira '4919'."""
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def pegar(df, idx):
    """Pega a coluna pela posição. Se não existir, devolve coluna vazia."""
    if idx < df.shape[1]:
        return df.iloc[:, idx]
    return pd.Series([None] * len(df), index=df.index, dtype="object")


def para_numero(v):
    """Texto/número -> float. Vazio = 0. Texto inválido = NaN (linha de cabeçalho)."""
    s = txt(v)
    if s == "":
        return 0.0
    try:
        if "," in s:
            s = s.replace(".", "").replace(",", ".")
        return float(s)
    except ValueError:
        return float("nan")


def converter_preco(v):
    """'1.949,90' -> 1949.90. Vazio ou inválido -> 0.0"""
    try:
        if v is None:
            return 0.0
        if pd.api.types.is_number(v):
            return 0.0 if pd.isna(v) else float(v)
        s = str(v).strip().replace("R$", "").replace(" ", "")
        if s == "":
            return 0.0
        if "," in s:
            s = s.replace(".", "").replace(",", ".")
        return float(s)
    except (ValueError, TypeError):
        return 0.0


# ======================================================================
# CORES E PREÇOS / CUSTOS
# ======================================================================
def normalizar_cor(v):
    """'03' -> '3'   |   '302' -> '302'   |   '0' -> '0'"""
    s = txt(v)
    limpo = s.lstrip("0")
    if limpo == "" and s != "":
        return "0"
    return limpo


def extrair_cor(codigo, mapa):
    """'4919-302' -> procura 302 no dicionário. Se não achar, mantém '302'."""
    if "-" not in codigo:
        return ""
    numero = codigo.rsplit("-", 1)[1].strip()
    return mapa.get(normalizar_cor(numero), numero)


def carregar_cores(pasta, log):
    arq = achar_arquivo(pasta, "cores")
    if arq is None:
        log("cores.xlsx não encontrado: a coluna Cor vai mostrar só o número.", "aviso")
        return {}
    df = ler_planilha(arq)
    col_cod, col_nome, inicio = 0, 1, 0
    if len(df):
        primeira = [txt(x).lower() for x in df.iloc[0]]
        if "codcor" in primeira and "nome" in primeira:
            col_cod, col_nome, inicio = primeira.index("codcor"), primeira.index("nome"), 1
    if df.shape[1] <= max(col_cod, col_nome):
        raise ErroUsuario("O arquivo de cores precisa ter as colunas Codcor e Nome.")
    mapa = {}
    for cod, nome in zip(df.iloc[inicio:, col_cod], df.iloc[inicio:, col_nome]):
        chave, nome = normalizar_cor(cod), txt(nome)
        if chave and nome:
            mapa.setdefault(chave, nome)
    log(f"Cores carregadas: {len(mapa)}", "ok")
    return mapa


def carregar_precos_e_custos(pasta, log):
    arq = achar_arquivo(pasta, "Precos")
    if arq is None:
        log("Precos.xls não encontrado: Valor Uni, Valor Total e Custo ficarão 0.", "aviso")
        return {}, {}
    df = ler_planilha(arq)
    mapa_precos = {}
    mapa_custos = {}
    codigos = pegar(df, IDX_CODIGO).map(txt)
    precos = pegar(df, IDX_PRECO)
    custos = pegar(df, IDX_CUSTO)
    for cod, preco, custo in zip(codigos, precos, custos):
        if cod:
            mapa_precos.setdefault(cod, converter_preco(preco))
            mapa_custos.setdefault(cod, converter_preco(custo))
    log(f"Preços e Custos carregados: {len(mapa_precos)}", "ok")
    return mapa_precos, mapa_custos


# ======================================================================
# LEITURA DE UMA PLANILHA DE ESTOQUE
# ======================================================================
def ler_estoque(caminho, mapa_cores, dinamica=False, descartes=None):
    df = ler_planilha(caminho)
    codigo = pegar(df, IDX_CODIGO).map(txt)
    desc = pegar(df, IDX_DESCRICAO).map(txt)

    k = pegar(df, IDX_QTD_K)
    if dinamica:
        k_vazio = k.map(txt) == ""
        bruta = k.where(~k_vazio, pegar(df, IDX_QTD_J))
    else:
        bruta = k
    qtd = bruta.map(para_numero)

    valida = (codigo != "") & (desc != "") & codigo.str.contains(r"\d") & qtd.notna()
    tinha_texto = (codigo != "") | (desc != "")
    ignoradas = int((~valida & tinha_texto).sum())

    if descartes is not None:
        bruta_txt = bruta.map(txt)
        for i in codigo.index[~valida & tinha_texto]:
            c, d, q = codigo[i], desc[i], qtd[i]
            motivos = []
            if c == "":
                if d.upper().startswith("TOTAL") or pd.isna(q):
                    continue
                motivos.append("Sem código")
            elif not any(ch.isdigit() for ch in c):
                continue
            if d == "" and c != "":
                motivos.append("Sem descrição")
            if pd.isna(q):
                motivos.append("Quantidade vazia ou inválida")
            if motivos:
                descartes.append({
                    "Arquivo de origem": Path(caminho).name,
                    "Código": c,
                    "Descrição": d,
                    "Cor": "",
                    "Quantidade": bruta_txt[i],
                    "Motivo": "Linha não lida: " + "; ".join(motivos),
                })

    tabela = pd.DataFrame({
        "Codigo": codigo,
        "Descrição": desc,
        "Cor": codigo.map(lambda c: extrair_cor(c, mapa_cores)),
        "Qtd": qtd,
    })[valida]

    tabela = tabela.groupby(["Codigo", "Descrição", "Cor"], as_index=False, sort=False)["Qtd"].sum()
    return tabela, ignoradas


def inteiros_quando_possivel(df, colunas):
    for c in colunas:
        if (df[c] == df[c].round()).all():
            df[c] = df[c].round().astype("int64")


# ======================================================================
# SALVAR EXCEL COM O LAYOUT DA EMPRESA
# ======================================================================
VERDE_DESTAQUE = "CCFFCC"
MOEDA_FORMATO = '_-"R$ "* #,##0.00_-;-"R$ "* #,##0.00_-;_-"R$ "* "-"??_-;_-@_-'

LARGURAS_PADRAO = {
    "Codigo": 13, "Descrição": 52, "Cor": 24, "TOTAL": 4.5,
    "Valor Uni": 15, "Valor Total": 17, "Custo": 15, "Custo Total": 17,
}


def titulo_relatorio():
    hoje = date.today()
    return f"RELAÇÃO GERAL DE ESTOQUE - {hoje.day:02d} DE {MESES_PT[hoje.month - 1]} DE {hoje.year}"


def salvar_excel(caminho, abas):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    titulo = titulo_relatorio()
    borda_fina = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000")
    )

    COLUNAS_VERTICAL = set(LOJAS + ARQUIVOS_PARATIBE + ARQUIVOS_BARCELONA + ["Avaria", "TOTAL", "PARATIBE"])
    COLUNAS_JUSTAS = set(LOJAS + ARQUIVOS_PARATIBE + ARQUIVOS_BARCELONA + ["Avaria", "TOTAL", "PARATIBE"])

    with pd.ExcelWriter(caminho, engine="openpyxl") as escritor:
        for nome_aba, cfg in abas.items():
            df = cfg["df"]
            banner = cfg.get("banner")
            colunas_verdes = cfg.get("colunas_verdes", set())
            n_col = len(df.columns)

            linha_cabecalho = 4

            df.to_excel(escritor, sheet_name=nome_aba, index=False, startrow=linha_cabecalho - 1)
            ws = escritor.sheets[nome_aba]

            # Calcular o custo total financeiro e venda total financeira
            valor_geral_venda = float(df["Valor Total"].sum()) if "Valor Total" in df.columns else 0.0
            if "Custo Total" in df.columns:
                valor_geral_custo = float(df["Custo Total"].sum())
            elif "Custo" in df.columns and "TOTAL" in df.columns:
                valor_geral_custo = float((df["TOTAL"] * df["Custo"]).sum())
            elif "Custo" in df.columns and len(df.columns) >= 4:
                # Pega a coluna de quantidade da loja específica
                col_qtd = df.columns[3]
                valor_geral_custo = float((df[col_qtd] * df["Custo"]).sum())
            else:
                valor_geral_custo = 0.0

            idx_valor_uni = df.columns.get_loc("Valor Uni") + 1 if "Valor Uni" in df.columns else n_col - 2

            # Limites de coluna do layout: o banner ocupa só Codigo+Descrição (A:B), então o rótulo
            # "TOTAL VENDA:"/"TOTAL CUSTO:" começa na coluna Cor (bem larga) e vai até uma coluna antes
            # de onde o valor começa (idx_valor_uni) — isso garante espaço de sobra para o texto do
            # rótulo em QUALQUER tabela, não importa quantas colunas de loja ela tenha.
            col_fim_banner = 2      # A2:B3 para o Banner
            col_ini_rotulo = 3      # TOTAL: e TOTAL CUSTO: (começa na coluna Cor)
            col_fim_rotulo = max(col_ini_rotulo, idx_valor_uni - 1)

            # --- 1) Título (Linha 1) com Bordas ---
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_col)
            for c_idx in range(1, n_col + 1):
                cell = ws.cell(row=1, column=c_idx)
                cell.border = borda_fina
            c1 = ws.cell(row=1, column=1, value=titulo)
            c1.font = Font(bold=True, size=14, name="Arial")
            c1.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[1].height = 22

            # --- 2) Faixa colorida / Identificador da Aba (A2:B3 ou A2:C3) com Bordas ---
            if banner is not None:
                texto_banner, cor_banner = banner
                ws.merge_cells(start_row=2, start_column=1, end_row=3, end_column=col_fim_banner)
                fill_banner = PatternFill("solid", fgColor=cor_banner)
                font_banner = Font(bold=True, italic=True, size=14, color="FFFFFF", name="Arial")

                for r in (2, 3):
                    for col in range(1, col_fim_banner + 1):
                        cell = ws.cell(row=r, column=col)
                        cell.fill = fill_banner
                        cell.font = font_banner
                        cell.border = borda_fina
                        cell.alignment = Alignment(horizontal="center", vertical="center")

                ws.cell(row=2, column=1, value=texto_banner)
            else:
                # Nas abas secundárias (Ponta de Estoque, Assistência, Avaria), insere o nome da aba em A2:B3
                ws.merge_cells(start_row=2, start_column=1, end_row=3, end_column=col_fim_banner)
                fill_sub = PatternFill("solid", fgColor="EFEFEF")
                font_sub = Font(bold=True, italic=True, size=12, color="000000", name="Arial")

                for r in (2, 3):
                    for col in range(1, col_fim_banner + 1):
                        cell = ws.cell(row=r, column=col)
                        cell.fill = fill_sub
                        cell.font = font_sub
                        cell.border = borda_fina
                        cell.alignment = Alignment(horizontal="center", vertical="center")

                ws.cell(row=2, column=1, value=nome_aba.upper())

            ws.row_dimensions[2].height = 20
            ws.row_dimensions[3].height = 20

            # --- 3) Linhas do TOTAL Venda (Linha 2) e TOTAL CUSTO (Linha 3) com Bordas ---
            # Linha 2: TOTAL:
            ws.merge_cells(start_row=2, start_column=col_ini_rotulo, end_row=2, end_column=col_fim_rotulo)
            for col in range(col_ini_rotulo, col_fim_rotulo + 1):
                ws.cell(row=2, column=col).border = borda_fina
            c2 = ws.cell(row=2, column=col_ini_rotulo, value="TOTAL VENDA:")
            c2.font = Font(bold=True, size=13, name="Arial")
            c2.alignment = Alignment(horizontal="right", vertical="center")

            ws.merge_cells(start_row=2, start_column=idx_valor_uni, end_row=2, end_column=n_col)
            for col in range(idx_valor_uni, n_col + 1):
                ws.cell(row=2, column=col).border = borda_fina
            c2_val = ws.cell(row=2, column=idx_valor_uni, value=valor_geral_venda)
            c2_val.font = Font(bold=True, size=13, name="Arial")
            c2_val.number_format = MOEDA_FORMATO
            c2_val.alignment = Alignment(horizontal="center", vertical="center")

            # Linha 3: TOTAL CUSTO:
            ws.merge_cells(start_row=3, start_column=col_ini_rotulo, end_row=3, end_column=col_fim_rotulo)
            for col in range(col_ini_rotulo, col_fim_rotulo + 1):
                ws.cell(row=3, column=col).border = borda_fina
            c3 = ws.cell(row=3, column=col_ini_rotulo, value="TOTAL CUSTO:")
            c3.font = Font(bold=True, size=13, name="Arial")
            c3.alignment = Alignment(horizontal="right", vertical="center")

            ws.merge_cells(start_row=3, start_column=idx_valor_uni, end_row=3, end_column=n_col)
            for col in range(idx_valor_uni, n_col + 1):
                ws.cell(row=3, column=col).border = borda_fina
            c3_val = ws.cell(row=3, column=idx_valor_uni, value=valor_geral_custo)
            c3_val.font = Font(bold=True, size=13, name="Arial")
            c3_val.number_format = MOEDA_FORMATO
            c3_val.alignment = Alignment(horizontal="center", vertical="center")

            # --- 4) Cabeçalho da tabela (Linha 4) ---
            ws.row_dimensions[linha_cabecalho].height = 80

            for i, coluna in enumerate(df.columns, start=1):
                celula = ws.cell(row=linha_cabecalho, column=i)
                celula.font = Font(bold=True, color="000000", name="Arial")
                celula.border = borda_fina

                if coluna in colunas_verdes:
                    celula.fill = PatternFill("solid", fgColor=VERDE_DESTAQUE)

                if coluna in COLUNAS_VERTICAL:
                    celula.alignment = Alignment(horizontal="center", vertical="bottom", textRotation=90)
                else:
                    celula.alignment = Alignment(horizontal="center", vertical="bottom")

            # --- 5) Dados da tabela e largura justa das colunas das lojas ---
            for i, coluna in enumerate(df.columns, start=1):
                letra = get_column_letter(i)
                if coluna in COLUNAS_JUSTAS:
                    ws.column_dimensions[letra].width = 4.5
                else:
                    ws.column_dimensions[letra].width = LARGURAS_PADRAO.get(coluna, 12)

                verde = coluna in colunas_verdes
                moeda = coluna in ("Valor Uni", "Valor Total", "Custo", "Custo Total")
                for linha in range(linha_cabecalho + 1, linha_cabecalho + 1 + len(df)):
                    cel = ws.cell(row=linha, column=i)
                    cel.border = borda_fina
                    if verde:
                        cel.fill = PatternFill("solid", fgColor=VERDE_DESTAQUE)
                    if moeda:
                        cel.number_format = MOEDA_FORMATO

            # --- 6) Congelar cabeçalho ---
            ws.freeze_panes = f"A{linha_cabecalho + 1}"


# ======================================================================
# SCRIPT 1: LOJAS
# ======================================================================
def processar_lojas(pasta, log):
    mapa_cores = carregar_cores(pasta, log)
    precos, custos = carregar_precos_e_custos(pasta, log)

    tabelas = {}
    nomes_arquivos = {}
    descartes = []
    for loja in LOJAS:
        arq = achar_arquivo(pasta, loja.capitalize())
        if arq is None:
            log(f"{loja}: arquivo não encontrado. Quantidade 0 em todos os produtos.", "aviso")
            tabelas[loja] = None
            continue
        log(f"Lendo {arq.name} ...")
        tab, ignoradas = ler_estoque(arq, mapa_cores, descartes=descartes)
        nomes_arquivos[loja] = arq.name
        log(f"{loja}: {len(tab)} produtos, {int(tab['Qtd'].sum())} peças ({ignoradas} linhas de cabeçalho/total descartadas)", "ok")
        tabelas[loja] = tab

    if all(t is None for t in tabelas.values()):
        raise ErroUsuario("Não encontrei nenhuma planilha de loja (Abreu, Bezerros, Igarassu, Nsrao) nesta pasta.")

    dados_barcelona = construir_dados_barcelona(pasta, log, mapa_cores, precos, custos, descartes=descartes)
    geral_paratibe = dados_barcelona["geral"]

    chaves_cols = ["Codigo", "Descrição", "Cor"]
    todas = pd.concat(
        [t[chaves_cols] for t in tabelas.values() if t is not None]
        + [geral_paratibe[chaves_cols]]
    )
    resultado = todas.drop_duplicates().reset_index(drop=True)

    for loja, tab in tabelas.items():
        if tab is None:
            resultado[loja] = 0.0
        else:
            resultado = resultado.merge(tab.rename(columns={"Qtd": loja}), on=chaves_cols, how="left")
            resultado[loja] = resultado[loja].fillna(0.0)

    resultado = resultado.merge(
        geral_paratibe[chaves_cols + ["Paratibe"]], on=chaves_cols, how="left"
    )
    resultado["Paratibe"] = resultado["Paratibe"].fillna(0.0)

    resultado["TOTAL"] = resultado[LOJAS + ["Paratibe"]].sum(axis=1)
    resultado["Valor Uni"] = resultado["Codigo"].map(precos).fillna(0.0)
    resultado["Valor Total"] = (resultado["TOTAL"] * resultado["Valor Uni"]).round(2)
    resultado["Custo"] = resultado["Codigo"].map(custos).fillna(0.0)
    resultado["Custo Total"] = (resultado["TOTAL"] * resultado["Custo"]).round(2)
    resultado = resultado.sort_values("Descrição", key=lambda s: s.str.upper()).reset_index(drop=True)
    inteiros_quando_possivel(resultado, LOJAS + ["Paratibe", "TOTAL"])

    resultado = resultado.rename(columns={"Paratibe": "PARATIBE"})
    colunas = chaves_cols + LOJAS + ["PARATIBE", "TOTAL", "Valor Uni", "Valor Total", "Custo", "Custo Total"]
    resultado = resultado[colunas]

    ponta_casabela = resultado[resultado["PARATIBE"] <= LIMITE_PONTA_ESTOQUE].reset_index(drop=True)

    saida = Path(pasta) / SAIDA_LOJAS
    log(f"Salvando {saida.name} ...")
    salvar_excel(saida, {
        "Igarassu": {
            "df": resultado,
            "banner": FAIXA_CASABELA,
            "colunas_verdes": {"ABREU", "IGARASSU", "PARATIBE"},
        },
        "Ponta de Estoque": {
            "df": ponta_casabela,
            "banner": None,
            "colunas_verdes": {"ABREU", "IGARASSU", "PARATIBE"},
        },
        "Assistencia": {
            "df": dados_barcelona["assistencia"],
            "banner": None,
            "colunas_verdes": {"Assistencia"},
        },
    })

    sem_preco = int((resultado["Valor Uni"] == 0).sum())
    if precos and sem_preco:
        log(f"{sem_preco} produtos ficaram sem preço (Valor Uni = 0).", "aviso")

    fontes_b = dados_barcelona["fontes"]
    conferencias = [(nomes_arquivos[l], t, "Igarassu") for l, t in tabelas.items() if t is not None]
    conferencias += [
        (fontes_b[ARQUIVO_GERAL_CASABELA][0], fontes_b[ARQUIVO_GERAL_CASABELA][1], "Igarassu"),
        (fontes_b["Assistencia"][0], fontes_b["Assistencia"][1], "Assistencia"),
    ]
    nao_gerados = conferir_nao_gerados(pasta, log, saida, conferencias, descartes)

    costo_total_geral = resultado["Custo Total"].sum()

    return {
        "arquivo": saida,
        "resumo": [
            ("Produtos", f"{len(resultado)}"),
            ("Peças por loja", "  |  ".join(f"{l} {int(resultado[l].sum())}" for l in LOJAS)),
            ("Peças Paratibe", f"{int(resultado['PARATIBE'].sum())}"),
            ("Total de peças", f"{int(resultado['TOTAL'].sum()):,}".replace(",", ".")),
            ("Valor total", dinheiro(resultado["Valor Total"].sum())),
            ("Custo total", dinheiro(costo_total_geral)),
            ("Ponta de Estoque / Assistência",
             f"{len(ponta_casabela)} / {len(dados_barcelona['assistencia'])}"),
        ],
        "nao_gerados": nao_gerados,
    }


# ======================================================================
# SCRIPT 2: PARATIBE
# ======================================================================
def montar_aba(tab, nome_coluna, precos, custos):
    df = tab.rename(columns={"Qtd": nome_coluna}).copy()
    df["TOTAL"] = df[nome_coluna]
    df["Valor Uni"] = df["Codigo"].map(precos).fillna(0.0)
    df["Valor Total"] = (df["TOTAL"] * df["Valor Uni"]).round(2)
    df["Custo"] = df["Codigo"].map(custos).fillna(0.0)
    df["Custo Total"] = (df["TOTAL"] * df["Custo"]).round(2)
    df = df.sort_values("Descrição", key=lambda s: s.str.upper()).reset_index(drop=True)
    inteiros_quando_possivel(df, [nome_coluna, "TOTAL"])
    return df[["Codigo", "Descrição", "Cor", nome_coluna, "TOTAL", "Valor Uni", "Valor Total", "Custo", "Custo Total"]]


def codigos_gravados(caminho, aba):
    df = pd.read_excel(caminho, sheet_name=aba, header=3, dtype=str)
    return set(df["Codigo"].dropna().map(txt))


def conferir_nao_gerados(pasta, log, saida, conferencias, descartes):
    """Compara o que foi lido de cada arquivo com o que foi gravado em `saida`.

    conferencias: lista de (arquivo_origem, tabela_lida, aba_destino).
    """
    linhas = []
    gravados = {}
    for origem, tab, aba in conferencias:
        if tab is None or tab.empty:
            continue
        if aba not in gravados:
            gravados[aba] = codigos_gravados(saida, aba)
        for _, r in tab[~tab["Codigo"].isin(gravados[aba])].iterrows():
            linhas.append({
                "Arquivo de origem": origem,
                "Código": r["Codigo"],
                "Descrição": r["Descrição"],
                "Cor": r["Cor"],
                "Quantidade": r["Qtd"],
                "Motivo": f"Foi lido, mas não apareceu na aba '{aba}' da planilha gerada",
            })
    linhas.extend(descartes)

    caminho = Path(pasta) / SAIDA_NAO_GERADOS
    if not linhas:
        log("Conferência: todos os produtos lidos estão na planilha gerada.", "ok")
        return None

    log(f"⚠ {len(linhas)} produto(s)/linha(s) não gerados na planilha. Detalhes em {caminho.name}", "aviso")
    for l in linhas[:20]:
        log(f"   {l['Código']} ({l['Arquivo de origem']}): {l['Motivo']}", "aviso")
    if len(linhas) > 20:
        log(f"   ... e mais {len(linhas) - 20} no arquivo {caminho.name}", "aviso")

    try:
        relatorio = pd.DataFrame(linhas)
        with pd.ExcelWriter(caminho, engine="openpyxl") as escritor:
            relatorio.to_excel(escritor, sheet_name="Produtos não gerados", index=False)
            ws = escritor.sheets["Produtos não gerados"]
            for col, larg in zip("ABCDEF", (22, 14, 52, 20, 12, 70)):
                ws.column_dimensions[col].width = larg
            for cel in ws[1]:
                cel.font = cel.font.copy(bold=True)
            ws.freeze_panes = "A2"
    except PermissionError:
        log(f"Feche o arquivo {caminho.name} para eu poder atualizá-lo.", "aviso")
        caminho = None

    return {"total": len(linhas), "arquivo": caminho, "exemplos": linhas[:5]}


def construir_dados_barcelona(pasta, log, mapa_cores, precos, custos, arquivo_geral=ARQUIVO_GERAL_CASABELA, descartes=None):
    """Lê <arquivo_geral>/Assistencia/Deposito e monta Geral, Ponta de Estoque, Assistencia e Avaria."""
    arquivos = [arquivo_geral, "Assistencia", "Deposito"]
    abas = {}
    fontes = {}
    for base in arquivos:
        arq = achar_arquivo(pasta, base)
        if arq is None:
            log(f"{base}: arquivo não encontrado. A aba ficará vazia.", "aviso")
            tab = pd.DataFrame({"Codigo": [], "Descrição": [], "Cor": [], "Qtd": []})
        else:
            log(f"Lendo {arq.name} ...")
            tab, ignoradas = ler_estoque(arq, mapa_cores, dinamica=True, descartes=descartes)
            log(f"{base}: {len(tab)} produtos, {int(tab['Qtd'].sum())} peças ({ignoradas} linhas de cabeçalho/total descartadas)", "ok")
        fontes[base] = (arq.name if arq else base, tab)
        abas[base] = montar_aba(tab, base, precos, custos)

    if "Deposito" in abas:
        abas["Deposito"] = abas["Deposito"].rename(columns={"Deposito": "Avaria"})

    geral = abas[arquivo_geral]
    ponta = geral[geral[arquivo_geral] <= LIMITE_PONTA_ESTOQUE]
    log(f"Ponta de Estoque ({arquivo_geral} <= {LIMITE_PONTA_ESTOQUE}): {len(ponta)} produtos", "ok")

    return {
        "geral": geral,
        "ponta": ponta,
        "assistencia": abas["Assistencia"],
        "avaria": abas["Deposito"],
        "coluna_geral": arquivo_geral,
        "fontes": fontes,
    }


def processar_paratibe(pasta, log):
    mapa_cores = carregar_cores(pasta, log)
    precos, custos = carregar_precos_e_custos(pasta, log)

    arq_p = achar_arquivo(pasta, ARQUIVO_GERAL_BARCELONA)
    if arq_p is None:
        raise ErroUsuario(f"Não encontrei o arquivo {ARQUIVO_GERAL_BARCELONA}.xls nesta pasta.")

    descartes = []
    dados = construir_dados_barcelona(pasta, log, mapa_cores, precos, custos,
                                       arquivo_geral=ARQUIVO_GERAL_BARCELONA, descartes=descartes)
    geral, ponta = dados["geral"], dados["ponta"]
    coluna_geral = dados["coluna_geral"]

    saida = Path(pasta) / SAIDA_PARATIBE
    log(f"Salvando {saida.name} ...")
    salvar_excel(saida, {
        "Geral": {
            "df": geral,
            "banner": FAIXA_BARCELONA,
            "colunas_verdes": {coluna_geral},
        },
        "Ponta de Estoque": {
            "df": ponta,
            "banner": None,
            "colunas_verdes": {coluna_geral},
        },
        "Assistencia": {
            "df": dados["assistencia"],
            "banner": None,
            "colunas_verdes": {"Assistencia"},
        },
        "Avaria": {
            "df": dados["avaria"],
            "banner": None,
            "colunas_verdes": {"Avaria"},
        },
    })

    fontes = dados["fontes"]
    nao_gerados = conferir_nao_gerados(pasta, log, saida, [
        (fontes[ARQUIVO_GERAL_BARCELONA][0], fontes[ARQUIVO_GERAL_BARCELONA][1], "Geral"),
        (fontes["Assistencia"][0], fontes["Assistencia"][1], "Assistencia"),
        (fontes["Deposito"][0], fontes["Deposito"][1], "Avaria"),
    ], descartes)

    custo_total_geral = geral["Custo Total"].sum()

    return {
        "arquivo": saida,
        "resumo": [
            ("Produtos (Geral)", f"{len(geral)}"),
            ("Ponta de Estoque", f"{len(ponta)}"),
            ("Assistência / Depósito", f"{len(dados['assistencia'])} / {len(dados['avaria'])}"),
            ("Valor total (Geral)", dinheiro(geral["Valor Total"].sum())),
            ("Custo total (Geral)", dinheiro(custo_total_geral)),
        ],
        "nao_gerados": nao_gerados,
    }


def dinheiro(valor):
    s = f"{valor:,.2f}"
    return "R$ " + s.replace(",", "X").replace(".", ",").replace("X", ".")


def abrir_no_sistema(caminho):
    caminho = str(caminho)
    if sys.platform.startswith("win"):
        os.startfile(caminho)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", caminho])
    else:
        subprocess.Popen(["xdg-open", caminho])


# ======================================================================
# INTERFACE GRÁFICA
# ======================================================================
COR_OK = "#1B7F3B"
COR_ERRO = "#C62828"
COR_AVISO = "#B26A00"
COR_CASABELA = "#1F3A5F"   # mesmo azul da faixa "CASABELLA MÓVEIS" no Excel, ajustado para tela
COR_BARCELONA = "#C62126"  # mesmo vermelho da faixa "BARCELONA MAGAZINE" no Excel, ajustado para tela
COR_TEXTO = "#22262B"
COR_TEXTO_FRACO = "#6B7280"
COR_FUNDO = "#F3F4F6"
COR_CARD = "#FFFFFF"
COR_BORDA = "#E2E4E8"
COR_CHIP = "#F0F1F3"

LOGO_PNG_BASE64 = (
    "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"
)




class StatusChip(ttk.Frame):
    """Etiqueta compacta: símbolo + nome do arquivo, ex.: '✔ Abreu.xlsx'."""

    def __init__(self, pai, rotulo):
        super().__init__(pai, style="Chip.TFrame")
        self.simbolo = ttk.Label(self, text="…", style="ChipSimbolo.TLabel", width=2)
        self.simbolo.pack(side="left", padx=(6, 0), pady=3)
        self.texto = ttk.Label(self, text=rotulo, style="Chip.TLabel")
        self.texto.pack(side="left", padx=(2, 8), pady=3)

    def definir(self, ok, texto):
        self.texto.config(text=texto)
        if ok:
            self.simbolo.config(text="✔", foreground=COR_OK)
        else:
            self.simbolo.config(text="✖", foreground=COR_ERRO)


class CartaoGerar(ttk.Frame):
    """
    Card de ação: nome da loja/marca, descrição, checklist dos arquivos
    necessários e um botão grande para gerar o resultado. A cor de destaque
    é a mesma cor da faixa usada dentro da planilha gerada, para ligar
    visualmente o card ao arquivo Excel que ele produz.
    """

    def __init__(self, pai, titulo, subtitulo, arquivos, cor, texto_botao, comando):
        super().__init__(pai, style="Card.TFrame", padding=0)
        self.chips = {}

        faixa = tk.Frame(self, background=cor, height=6)
        faixa.pack(fill="x", side="top")

        corpo = ttk.Frame(self, style="Card.TFrame", padding=(18, 14, 18, 16))
        corpo.pack(fill="both", expand=True)

        ttk.Label(corpo, text=titulo, style="CardTitulo.TLabel", foreground=cor).pack(anchor="w")
        ttk.Label(corpo, text=subtitulo, style="CardSub.TLabel", wraplength=280,
                  justify="left").pack(anchor="w", pady=(2, 10))

        grade = ttk.Frame(corpo, style="Card.TFrame")
        grade.pack(fill="x", pady=(0, 14))
        colunas = 2 if len(arquivos) > 2 else 1
        for idx, base in enumerate(arquivos):
            chip = StatusChip(grade, f"{base}.xls/.xlsx")
            chip.grid(row=idx // colunas, column=idx % colunas, sticky="w", padx=(0, 4), pady=2)
            self.chips[base] = chip

        self.botao = tk.Button(
            corpo, text=texto_botao, command=comando, cursor="hand2",
            bg=cor, fg="white", activebackground=cor, activeforeground="white",
            font=("Segoe UI", 11, "bold"), relief="flat", bd=0, padx=14, pady=10,
        )
        self.botao.pack(fill="x", side="bottom")

    def atualizar_status(self, pasta):
        for base, chip in self.chips.items():
            arq = achar_arquivo(pasta, base) if pasta.is_dir() else None
            chip.definir(bool(arq), arq.name if arq else f"{base}.xls/.xlsx  (não encontrado)")

    def ocupado(self, sim):
        self.botao.config(state="disabled" if sim else "normal",
                           cursor="watch" if sim else "hand2")


class App(tk.Tk if tk else object):
    def __init__(self):
        super().__init__()
        self.title("RSi9 | Estoque")
        self.logo = tk.PhotoImage(data=LOGO_PNG_BASE64)
        try:
            self.iconphoto(True, self.logo)
        except tk.TclError:
            pass
        self.configure(background=COR_FUNDO)
        self.geometry("980x780")
        self.minsize(860, 660)

        self.pasta = tk.StringVar(value=str(Path(__file__).resolve().parent))
        self.fila = queue.Queue()
        self.ultimo_arquivo = None
        self.cartoes = {}
        self.chips_apoio = {}
        self.log_visivel = False

        self.estilos()
        self.montar()
        self.pasta.trace_add("write", lambda *_: self.atualizar_status())
        self.bind("<FocusIn>", lambda e: self.atualizar_status())
        self.atualizar_status()
        self.after(100, self.ler_fila)

    # ---------- visual ----------
    def estilos(self):
        st = ttk.Style(self)
        if "clam" in st.theme_names():
            st.theme_use("clam")
        fonte = "Segoe UI"

        st.configure(".", background=COR_FUNDO, foreground=COR_TEXTO, font=(fonte, 10))
        st.configure("TFrame", background=COR_FUNDO)
        st.configure("TLabel", background=COR_FUNDO, foreground=COR_TEXTO)

        st.configure("Titulo.TLabel", font=(fonte, 17, "bold"), foreground=COR_TEXTO)
        st.configure("Sub.TLabel", font=(fonte, 10), foreground=COR_TEXTO_FRACO)

        st.configure("Card.TFrame", background=COR_CARD)
        st.configure("CardTitulo.TLabel", font=(fonte, 14, "bold"), background=COR_CARD)
        st.configure("CardSub.TLabel", font=(fonte, 9), background=COR_CARD, foreground=COR_TEXTO_FRACO)

        st.configure("Chip.TFrame", background=COR_CHIP)
        st.configure("Chip.TLabel", background=COR_CHIP, font=(fonte, 9), foreground=COR_TEXTO)
        st.configure("ChipSimbolo.TLabel", background=COR_CHIP, font=(fonte, 9, "bold"))

        st.configure("Painel.TLabelframe", background=COR_CARD, bordercolor=COR_BORDA,
                     relief="solid", borderwidth=1)
        st.configure("Painel.TLabelframe.Label", font=(fonte, 10, "bold"),
                     background=COR_FUNDO, foreground=COR_TEXTO)
        st.configure("PainelCorpo.TFrame", background=COR_CARD)

        st.configure("TButton", font=(fonte, 10), padding=6)
        st.configure("Link.TButton", font=(fonte, 9), foreground=COR_CASABELA)
        st.configure("Ajuda.TButton", font=(fonte, 9), padding=(10, 4))

    def montar(self):
        raiz = ttk.Frame(self, padding=18)
        raiz.pack(fill="both", expand=True)

        # ---------------- Cabeçalho ----------------
        cabecalho = ttk.Frame(raiz)
        cabecalho.pack(fill="x", pady=(0, 16))
        ttk.Label(cabecalho, image=self.logo).pack(side="left")
        texto_cab = ttk.Frame(cabecalho)
        texto_cab.pack(side="left", padx=14)
        ttk.Label(texto_cab, text="Estoque | Juntar Planilhas", style="Titulo.TLabel").pack(anchor="w")
        ttk.Label(texto_cab, text="Escolha a pasta, confira os arquivos e clique em Gerar.",
                  style="Sub.TLabel").pack(anchor="w")
        ttk.Button(cabecalho, text="Ajuda", style="Ajuda.TButton",
                   command=self.mostrar_ajuda).pack(side="right", anchor="n")

        # ---------------- Pasta de trabalho ----------------
        painel_pasta = ttk.LabelFrame(raiz, text=" Pasta de trabalho ", style="Painel.TLabelframe", padding=0)
        painel_pasta.pack(fill="x", pady=(0, 14))
        corpo_pasta = ttk.Frame(painel_pasta, style="PainelCorpo.TFrame", padding=14)
        corpo_pasta.pack(fill="x")

        linha = ttk.Frame(corpo_pasta, style="PainelCorpo.TFrame")
        linha.pack(fill="x")
        entrada = ttk.Entry(linha, textvariable=self.pasta, font=("Segoe UI", 10))
        entrada.pack(side="left", fill="x", expand=True, ipady=3)
        ttk.Button(linha, text="Escolher pasta...", command=self.escolher_pasta).pack(side="left", padx=(8, 0))

        apoio = ttk.Frame(corpo_pasta, style="PainelCorpo.TFrame")
        apoio.pack(fill="x", pady=(10, 0))
        ttk.Label(apoio, text="Arquivos de apoio:", style="CardSub.TLabel").pack(side="left", padx=(0, 6))
        for base, rotulo in (("cores", "cores.xlsx"), ("Precos", "Precos.xls")):
            chip = StatusChip(apoio, rotulo)
            chip.pack(side="left", padx=(0, 6))
            self.chips_apoio[base] = chip

        # ---------------- Dois cards lado a lado ----------------
        linha_cards = ttk.Frame(raiz)
        linha_cards.pack(fill="x", pady=(0, 14))
        linha_cards.columnconfigure(0, weight=1, uniform="cards")
        linha_cards.columnconfigure(1, weight=1, uniform="cards")

        cartao_lojas = CartaoGerar(
            linha_cards, NOME_ABA_LOJAS,
            "Gera 3 abas: Igarassu (Abreu/Bezerros/Igarassu/Nsrao/Paratibe), "
            "Ponta de Estoque e Assistencia.",
            [loja.capitalize() for loja in LOJAS], COR_CASABELA,
            "Gerar resultado.xlsx", lambda: self.iniciar("lojas"),
        )
        cartao_lojas.grid(row=0, column=0, sticky="nsew", padx=(0, 7))

        cartao_paratibe = CartaoGerar(
            linha_cards, NOME_ABA_PARATIBE,
            "Gera 4 abas: Geral, Ponta de Estoque (<= 10), Assistencia e Avaria.",
            ARQUIVOS_BARCELONA, COR_BARCELONA,
            "Gerar resultado_paratibe.xlsx", lambda: self.iniciar("paratibe"),
        )
        cartao_paratibe.grid(row=0, column=1, sticky="nsew", padx=(7, 0))

        self.cartoes = {"lojas": cartao_lojas, "paratibe": cartao_paratibe}

        self.progresso = ttk.Progressbar(raiz, mode="indeterminate")
        self.progresso.pack(fill="x", pady=(0, 12))

        # ---------------- Resultado ----------------
        painel_resultado = ttk.LabelFrame(raiz, text=" Resultado ", style="Painel.TLabelframe", padding=0)
        painel_resultado.pack(fill="x", pady=(0, 10))
        corpo_resultado = ttk.Frame(painel_resultado, style="PainelCorpo.TFrame", padding=14)
        corpo_resultado.pack(fill="x")

        self.resumo = ttk.Label(corpo_resultado, text="Nada gerado ainda.",
                                 style="CardSub.TLabel", justify="left")
        self.resumo.pack(anchor="w")
        botoes = ttk.Frame(corpo_resultado, style="PainelCorpo.TFrame")
        botoes.pack(anchor="w", pady=(10, 0))
        self.btn_abrir = ttk.Button(botoes, text="Abrir arquivo gerado", state="disabled",
                                    command=lambda: abrir_no_sistema(self.ultimo_arquivo))
        self.btn_abrir.pack(side="left")
        self.btn_pasta = ttk.Button(botoes, text="Abrir pasta", command=lambda: abrir_no_sistema(self.pasta.get()))
        self.btn_pasta.pack(side="left", padx=8)

        # ---------------- Registro (recolhido por padrão) ----------------
        self.btn_log = ttk.Button(raiz, text="▸ Ver registro técnico", style="Link.TButton",
                                  command=self.alternar_log)
        self.btn_log.pack(anchor="w")
        self.frame_log = ttk.Frame(raiz)
        self.log = ScrolledText(self.frame_log, height=9, state="disabled",
                                font=("Consolas", 9), wrap="word", borderwidth=1, relief="solid")
        self.log.pack(fill="both", expand=True, pady=(6, 0))
        self.log.tag_config("ok", foreground=COR_OK)
        self.log.tag_config("aviso", foreground=COR_AVISO)
        self.log.tag_config("erro", foreground=COR_ERRO)

    def alternar_log(self):
        self.log_visivel = not self.log_visivel
        if self.log_visivel:
            self.btn_log.config(text="▾ Ocultar registro técnico")
            self.frame_log.pack(fill="both", expand=True)
        else:
            self.btn_log.config(text="▸ Ver registro técnico")
            self.frame_log.pack_forget()

    def mostrar_ajuda(self):
        messagebox.showinfo(
            "Como usar",
            "1. Escolha a pasta onde estão as planilhas das lojas.\n"
            "2. Confira se os arquivos de apoio (cores e preços) e os arquivos "
            "de cada loja aparecem com ✔.\n"
            "3. Clique em 'Gerar' no card da loja que você quer processar.\n\n"
            "Se um arquivo estiver aberto no Excel no momento de gerar, "
            "feche-o e clique em 'Repetir' quando for avisado."
        )

    # ---------- ações ----------
    def escolher_pasta(self):
        escolhida = filedialog.askdirectory(initialdir=self.pasta.get(), title="Escolha a pasta das planilhas")
        if escolhida:
            self.pasta.set(str(Path(escolhida)))

    def atualizar_status(self):
        pasta = Path(self.pasta.get())
        existe = pasta.is_dir()
        for base, chip in self.chips_apoio.items():
            arq = achar_arquivo(pasta, base) if existe else None
            nome_base = "cores.xlsx" if base == "cores" else "Precos.xls"
            chip.definir(bool(arq), arq.name if arq else f"{nome_base}  (não encontrado)")
        for cartao in self.cartoes.values():
            cartao.atualizar_status(pasta)

    def escrever(self, msg, nivel="info"):
        self.log.config(state="normal")
        self.log.insert("end", msg + "\n", nivel)
        self.log.see("end")
        self.log.config(state="disabled")

    def ocupado(self, sim):
        for cartao in self.cartoes.values():
            cartao.ocupado(sim)
        if sim:
            self.progresso.start(12)
        else:
            self.progresso.stop()

    def iniciar(self, trabalho):
        pasta = Path(self.pasta.get())
        if not pasta.is_dir():
            messagebox.showerror("Pasta inválida", "A pasta escolhida não existe. Escolha outra.")
            return
        self.ocupado(True)
        self.btn_abrir.config(state="disabled")
        self.resumo.config(text="Trabalhando...")
        self.escrever("-" * 50)
        self.escrever("Começando..." + (f" ({NOME_ABA_LOJAS})" if trabalho == "lojas" else f" ({NOME_ABA_PARATIBE})"))
        threading.Thread(target=self.trabalhar, args=(trabalho, pasta), daemon=True).start()

    def trabalhar(self, trabalho, pasta):
        def log(msg, nivel="info"):
            self.fila.put(("log", msg, nivel))
        try:
            fn = processar_lojas if trabalho == "lojas" else processar_paratibe
            info = fn(pasta, log)
            self.fila.put(("fim", info))
        except PermissionError as e:
            nome = os.path.basename(e.filename) if getattr(e, "filename", None) else "um dos arquivos"
            self.fila.put(("permissao", trabalho, nome))
        except ErroUsuario as e:
            self.fila.put(("erro", str(e)))
        except Exception as e:
            self.fila.put(("erro", f"Erro inesperado: {e}"))

    def ler_fila(self):
        try:
            while True:
                item = self.fila.get_nowait()
                tipo = item[0]
                if tipo == "log":
                    self.escrever(item[1], item[2])
                elif tipo == "fim":
                    self.terminar(item[1])
                elif tipo == "erro":
                    self.ocupado(False)
                    self.resumo.config(text="Deu erro. Veja o registro técnico abaixo.")
                    self.escrever(item[1], "erro")
                    if not self.log_visivel:
                        self.alternar_log()
                    messagebox.showerror("Não foi possível gerar", item[1])
                elif tipo == "permissao":
                    self.ocupado(False)
                    self.escrever(f"O arquivo '{item[2]}' está aberto em outro programa.", "erro")
                    tentar = messagebox.askretrycancel(
                        "Arquivo aberto",
                        f"Não consegui usar o arquivo:\n\n{item[2]}\n\n"
                        "Ele deve estar aberto no Excel. Feche-o e clique em 'Repetir'.")
                    if tentar:
                        self.iniciar(item[1])
                    else:
                        self.resumo.config(text="Cancelado.")
        except queue.Empty:
            pass
        self.after(100, self.ler_fila)

    def terminar(self, info):
        self.ocupado(False)
        self.ultimo_arquivo = info["arquivo"]
        self.btn_abrir.config(state="normal")
        self.resumo.config(text="✔  " + "   |   ".join(f"{nome}: {valor}" for nome, valor in info["resumo"]))
        self.escrever(f"Pronto! Arquivo salvo: {info['arquivo']}", "ok")
        texto = f"Arquivo gerado:\n{info['arquivo'].name}"
        ng = info.get("nao_gerados")
        if ng:
            texto += f"\n\n⚠ {ng['total']} produto(s) não gerado(s)"
            if ng["arquivo"]:
                texto += f" — veja '{ng['arquivo'].name}'"
            for l in ng["exemplos"]:
                texto += f"\n• {l['Código']} ({l['Arquivo de origem']}): {l['Motivo']}"
            if ng["total"] > len(ng["exemplos"]):
                texto += "\n• ..."
        if messagebox.askyesno("Pronto!", texto + "\n\nQuer abrir agora?"):
            abrir_no_sistema(info["arquivo"])


def main():
    if tk is None:
        print("Seu Python não tem o tkinter. Reinstale o Python em python.org marcando a opção 'tcl/tk and IDLE'.")
        return
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    App().mainloop()


if __name__ == "__main__":
    main()