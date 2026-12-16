#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
============================================================
CONVERSOR DIGIO  ->  REGRAS / ENTIDADE / TABELA
Baseado no SCRIPT DEFINITIVO DIGIO (versão 13/12/2026)
+ regra FLAT / FLAT2 da planilha "Base de Alterações Comerciais - Virtaus"
============================================================

COMO USAR
---------
Execute o arquivo (duplo clique ou  python converter_digio.py ):

  1) abre a janela para ESCOLHER a planilha de condições comerciais do banco;
  2) abre a janela para NOMEAR os arquivos: escolha o convênio e a data
     (vigência) e a pasta de saída;
  3) gera 4 arquivos separados, no padrão de importação do sistema:

        REGRAS_DIGIO_<CONVENIO>_<AAAAMMDD>.xlsx
        ENTIDADE_DIGIO_<CONVENIO>_<AAAAMMDD>.xlsx
        TABELA_DIGIO_<CONVENIO>_<AAAAMMDD>.xlsx
        PRECIFICAÇÃO_DIGIO_<CONVENIO>_<AAAAMMDD>.xlsx   (layout da aba Sugestão,
                                                          com as fórmulas de precificação)

     Ex.: ENTIDADE_DIGIO_INSS_20261213.xlsx

As colunas da planilha do banco são localizadas PELO NOME do cabeçalho
(sem depender da posição, da linha do cabeçalho, de acentos ou de colunas
extras), então o layout pode mudar sem quebrar a conversão.

Uso por linha de comando (sem janelas):

  python converter_digio.py "arquivo.xlsx" --convenio INSS --vigencia 13/12/2026 --pasta saida

Requisito:  pip install openpyxl     (tkinter já vem com o Python do Windows)
"""

import argparse
import datetime as dt
import os
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------
# CONFIGURAÇÕES
# ----------------------------------------------------------------------
BANCO = "DIGIO"
FORMALIZACAO = "INDIFERENTE"
LINHA = "CONSIGNADO"

# Operações que nunca recebem bônus (mesmo havendo PARCELADA)
OPERACOES_SEM_BONUS = {"PORTABILIDADE"}

# Operações em que o bônus também é somado na FLAT2 (na FLAT soma sempre)
OPERACOES_BONUS_NA_FLAT2 = {"REFIN DA PORTABILIDADE"}

# Operações que fazem a planilha ter FLAT2 (Entidade e Tabela).
# Se o banco trouxer apenas NOVO / REFINANCIAMENTO, não gera linhas FLAT2.
OPERACOES_COM_FLAT2 = {"PORTABILIDADE", "REFIN DA PORTABILIDADE"}

# Desconto aplicado ao VP para chegar ao VF (coluna "VF-5% (>10%)")
DESCONTO_VF = Decimal("0.045")

# Faixas AD TOP, AD PRIME, SUB AD, DIAMANTE, AD ZERO:
# (limite, valor fixo abaixo do limite, dedução acima do limite)
FAIXAS_AD = [
    (Decimal("1.7572"), Decimal("0.5"), Decimal("1.25")),
    (Decimal("1.5089"), Decimal("0.5"), Decimal("1.0")),
    (Decimal("1.49935"), Decimal("0.5"), Decimal("0.75")),
    (Decimal("1.44205"), Decimal("0.5"), Decimal("0.5")),
    (Decimal("1.44205"), Decimal("0.7"), Decimal("0.25")),
]
DEGRAUS_AD = [  # (VF menor que, valor)
    (Decimal("0.4775"), Decimal("0")),
    (Decimal("0.573"), Decimal("0.25")),
    (Decimal("0.6685"), Decimal("0.3")),
    (Decimal("0.764"), Decimal("0.35")),
    (Decimal("0.8595"), Decimal("0.4")),
    (Decimal("0.955"), Decimal("0.45")),
]

# NOME PRODUTO (origem) -> OPERAÇÃO
OPERACOES = {
    "MARGEM LIVRE": "NOVO",
    "REFIN": "REFINANCIAMENTO",
    "RET REFIN": "REFINANCIAMENTO",
    "REFIN+MARGEM": "REFINANCIAMENTO",
    "PORTABILIDADE": "PORTABILIDADE",
    "PORTABILIDADE VINCULADO": "PORTABILIDADE",
    "PORTABILIDADE POS": "PORTABILIDADE",
    "REFIN DA PORTABILIDADE POS": "REFIN DA PORTABILIDADE",
    "REFIN DA PORTABILIDADE VINCULADO": "REFIN DA PORTABILIDADE",
    "REFIN DA PORT VINCULADO": "REFIN DA PORTABILIDADE",
}

# Base (BRUTO / LIQUIDO) por operação, conforme a planilha Virtaus
BASES = {
    "NOVO": dict(ent_flat="LIQUIDO", ent_parc="LIQUIDO", ent_flat2="LIQUIDO",
                 tab_flat="LIQUIDO", tab_flat2="LIQUIDO"),
    "REFINANCIAMENTO": dict(ent_flat="LIQUIDO", ent_parc="LIQUIDO", ent_flat2="LIQUIDO",
                            tab_flat="LIQUIDO", tab_flat2="LIQUIDO"),
    "REFIN DA PORTABILIDADE": dict(ent_flat="LIQUIDO", ent_parc="LIQUIDO", ent_flat2="BRUTO",
                                   tab_flat="LIQUIDO", tab_flat2="BRUTO"),
    "PORTABILIDADE": dict(ent_flat="BRUTO", ent_parc="BRUTO", ent_flat2="LIQUIDO",
                          tab_flat="BRUTO", tab_flat2="LIQUIDO"),
}

# Colunas da planilha do banco, localizadas pelo NOME (sem acento, sem
# pontuação, sem espaços, sem diferença de maiúsculas). Aceita variações.
COLS = {
    "empregador": ["NOMEEMPREGADOR"],
    "grupo": ["GRUPOCONVENIO"],
    "nome_produto": ["NOMEPRODUTO"],
    "tabela": ["CODIGOCONVENIOTABELA"],
    "descricao": ["DESCRICAOCONVENIOTABELA"],
    "prazo": ["PRAZO"],
    "taxa_ini": ["TAXAINICIAL"],
    "taxa_fim": ["TAXAFINAL"],
    "rem_vista": ["REMAVISTA"],
    "rem_prazo": ["REMAPRAZO"],
    "rem_saldo_port": ["REMAVISTASALDOPORT"],
    "ticket": ["TICKETMINIMO"],
    "min_parcela": ["MINIMOPARCELA", "PARCELAMINIMA"],
    "exclusivo": ["CONVENIOEXCLUSIVOSIMOUNAO"],
    "data_inicio": ["DATAINICIO"],
}
OBRIGATORIAS = ["tabela", "nome_produto", "prazo", "taxa_ini", "taxa_fim",
                "rem_vista", "rem_prazo"]
NOMES_AMIGAVEIS = {
    "tabela": "CÓDIGO CONVÊNIO/TABELA", "nome_produto": "NOME PRODUTO", "prazo": "PRAZO",
    "taxa_ini": "TAXA INICIAL", "taxa_fim": "TAXA FINAL", "rem_vista": "REM. A VISTA",
    "rem_prazo": "REM. A PRAZO",
}

CAB_REGRAS = ["ID", "Vigencia", "Banco", "Tipo", "Convenio", "Linha", "Nivel", "Produto",
              "Complemento", "Formalizacao", "Prazo De", "Prazo Ate", "Valor Bruto De",
              "Valor Bruto Ate", "Idade De", "Idade Ate", "Seguro De", "Seguro Ate",
              "Taxa De", "Taxa Ate", "Regra", "Valor Liquido De", "Valor Liquido Ate",
              "Parcelas Quitadas De", "Parcelas Quitadas Ate"]
CAB_ENTIDADE = ["Id", "Descricao", "Inicio", "Tipo", "Base", "Fator"]
CAB_TABELA = ["Id", "Descricao", "Inicio", "Tipo", "Base"] + [f"Tabela{i}" for i in range(1, 16)]
LARGURAS = {
    "Regras": [6, 12, 9, 24, 12, 13, 7, 9, 48, 14, 10, 10, 15, 15, 9, 9, 9, 9, 9, 9, 80, 15, 15, 18, 18],
    "Entidade": [6, 80, 12, 12, 10, 9],
    "Tabela": [6, 80, 12, 8, 10] + [9] * 15,
}

CENT = Decimal("0.01")


# ----------------------------------------------------------------------
# UTILITÁRIOS
# ----------------------------------------------------------------------
def norm(texto):
    """Maiúsculas, sem acento, espaços simplificados."""
    if texto is None:
        return ""
    s = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().upper()


def chave(texto):
    """Chave compacta de cabeçalho: só letras e números."""
    return re.sub(r"[^A-Z0-9]", "", norm(texto))


def vazio(v):
    return v is None or str(v).strip() == ""


def dec(v):
    """Célula -> Decimal (aceita número ou texto com vírgula)."""
    if vazio(v):
        return Decimal(0)
    if isinstance(v, str):
        s = v.replace("%", "").replace("R$", "").strip()
        if "," in s:
            s = s.replace(".", "").replace(",", ".")
        return Decimal(s)
    return Decimal(repr(round(float(v), 8)))


def pct(v):
    """Fração (0,0185) -> percentual com 2 casas (1,85)."""
    return (dec(v) * 100).quantize(CENT, rounding=ROUND_HALF_UP)


def virg(d, casas=2):
    q = Decimal(1).scaleb(-casas)
    return f"{d.quantize(q, rounding=ROUND_HALF_UP):f}".replace(".", ",")


def ponto_sem_zeros(d):
    """1.8 / 0.65 / 0 (ponto decimal, sem zeros à direita)."""
    if d == 0:
        return "0"
    return format(d.normalize(), "f")


def numero_excel(d):
    return int(d) if d == d.to_integral_value() else float(d)


def int_ou_decimal(d):
    return str(int(d)) if d == d.to_integral_value() else virg(d)


def arredonda_005(x):
    """ROUND(x/0,05;0)*0,05 do Excel (meio sempre para cima)."""
    return (x / Decimal("0.05")).quantize(Decimal(1), rounding=ROUND_HALF_UP) * Decimal("0.05")


def nome_arquivo(tipo, convenio, vigencia):
    """Padrão do sistema:  ENTIDADE_DIGIO_INSS_20261213.xlsx"""
    conv = re.sub(r'[\\/:*?"<>|]', "", convenio).strip().upper()
    conv = re.sub(r"\s+", "_", conv)
    return f"{tipo}_{BANCO}_{conv}_{vigencia:%Y%m%d}.xlsx"


# ----------------------------------------------------------------------
# LEITURA DA PLANILHA DO BANCO (POR NOME DE COLUNA)
# ----------------------------------------------------------------------
def ler_origem(caminho):
    """Localiza o cabeçalho em qualquer aba/linha e devolve {'idx', 'linhas'}."""
    wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
    ultimo_erro = None
    for ws in wb.worksheets:
        idx, linhas, numeros, vazias = None, [], [], 0
        for i, row in enumerate(ws.iter_rows(min_row=1, values_only=True), start=1):
            if idx is None:
                if i > 60:
                    break
                mapa = {}
                for j, c in enumerate(row):
                    k = chave(c)
                    if k:
                        mapa.setdefault(k, j)
                achados = {}
                for campo, sinonimos in COLS.items():
                    for s in sinonimos:
                        if s in mapa:
                            achados[campo] = mapa[s]
                            break
                faltam = [c for c in OBRIGATORIAS if c not in achados]
                if not faltam:
                    idx = achados
                elif len(faltam) <= 3 and "tabela" in achados:
                    ultimo_erro = ("colunas obrigatórias ausentes: "
                                   + ", ".join(NOMES_AMIGAVEIS[c] for c in faltam))
                continue
            if all(vazio(v) for v in row):
                vazias += 1
                if vazias >= 200:     # planilhas com milhões de linhas em branco
                    break
                continue
            vazias = 0
            linhas.append(row)
            numeros.append(i)
        if idx:
            return {"idx": idx, "linhas": linhas, "numeros": numeros}
    raise ValueError("Não encontrei o cabeçalho da planilha do banco"
                     + (f" ({ultimo_erro})." if ultimo_erro else
                        " (CÓDIGO CONVÊNIO/TABELA, NOME PRODUTO, PRAZO, TAXA INICIAL...)."))


def valor(origem, row, campo):
    j = origem["idx"].get(campo)
    return row[j] if j is not None and j < len(row) else None


def valores_distintos(origem, campo):
    vistos = []
    for row in origem["linhas"]:
        v = valor(origem, row, campo)
        if not vazio(v) and str(v).strip() not in vistos:
            vistos.append(str(v).strip())
    return vistos


def data_inicio_arquivo(origem):
    for row in origem["linhas"]:
        v = valor(origem, row, "data_inicio")
        if isinstance(v, (dt.datetime, dt.date)):
            return v
    return None


# ----------------------------------------------------------------------
# REGRAS DE NEGÓCIO DO SCRIPT
# ----------------------------------------------------------------------
def classificar_operacao(nome_produto):
    k = re.sub(r"\s*\+\s*", "+", norm(nome_produto))
    if k not in OPERACOES:
        raise ValueError(f"NOME PRODUTO sem classificação no script: '{nome_produto}'")
    return OPERACOES[k]


def calcular_bonus(operacao, parcelada):
    if operacao in OPERACOES_SEM_BONUS:
        return Decimal(0)
    return Decimal("1.5") if parcelada >= Decimal("6.00") else Decimal("1.0")


def montar_codigo(get, avisos, ref):
    ti, tf = dec(get("taxa_ini")), dec(get("taxa_fim"))
    for t in (ti, tf):
        if (t * 100) != pct(t):
            avisos.append(f"{ref}: taxa com mais de 2 casas ({t * 100}%) foi arredondada.")
    a, b = pct(ti), pct(tf)
    codigo = f"TAXA {virg(a)}%" if a == b else f"TAXA {virg(a)}% A {virg(b)}%"

    desc = str(get("descricao") or "")
    exclusivo = str(get("exclusivo") or "")
    ticket, min_parc = dec(get("ticket")), dec(get("min_parcela"))

    m_parc = re.search(r"PARC\.?\s*MIN\w*\s*[:R$ ]*(\d+(?:[.,]\d+)?)", desc, re.I)
    if m_parc or re.search(r"PARC\.?\s*MIN", desc, re.I):
        v = min_parc if min_parc else (dec(m_parc.group(1)) if m_parc else Decimal(0))
        if v:
            codigo += f" - PARC MIN {int_ou_decimal(v)}"
        else:
            avisos.append(f"{ref}: PARC MIN na descrição sem valor.")
    elif ticket:
        codigo += f" - TKT R$ {int_ou_decimal(ticket)}"
    elif min_parc:
        codigo += f" - PARC MIN {int_ou_decimal(min_parc)}"

    m_pd = re.search(r"T(?:A)?X\.?\s*PD\s*[:=]?\s*(\d+(?:[.,]\d+)?)", desc + " " + exclusivo, re.I)
    if m_pd:
        codigo += f" - TX PD {m_pd.group(1).replace('.', ',')}%"

    publico = " ".join(norm(get(k)) for k in ("empregador", "grupo", "descricao", "exclusivo"))
    if "PENSIONISTA" in publico:
        codigo += " - PENSIONISTA"
    return codigo


def parse_prazo(v, ref):
    if isinstance(v, str):
        m = re.match(r"^\s*(\d+)\s*-\s*(\d+)\s*$", v)
        if m:
            return int(m.group(1)), int(m.group(2))
        if v.strip().isdigit():
            return int(v), int(v)
        raise ValueError(f"{ref}: prazo não reconhecido: '{v}'")
    if vazio(v):
        raise ValueError(f"{ref}: prazo vazio")
    return int(float(v)), int(float(v))


def montar_registros(origem, convenio):
    """Converte todas as linhas. Linha com erro NÃO interrompe: vira um registro
    de erro, gravado com 0 em todos os campos (e listado no aviso final)."""
    registros, erros, avisos = [], [], []
    tem_saldo = "rem_saldo_port" in origem["idx"]
    numeros = origem.get("numeros") or list(range(1, len(origem["linhas"]) + 1))
    for row, linha_xl in zip(origem["linhas"], numeros):
        def get(campo, row=row):
            return valor(origem, row, campo)

        tabela_txt = "" if vazio(get("tabela")) else str(get("tabela")).strip()
        produto_txt = "" if vazio(get("nome_produto")) else str(get("nome_produto")).strip()
        try:
            if not tabela_txt:
                raise ValueError("sem CÓDIGO CONVÊNIO/TABELA")
            tabela = get("tabela")
            tabela = int(float(tabela)) if str(tabela).replace(".", "", 1).isdigit() else tabela_txt
            ref = f"tabela {tabela}"

            operacao = classificar_operacao(get("nome_produto"))
            pd_, pa_ = parse_prazo(get("prazo"), ref)
            flat, parc = pct(get("rem_vista")), pct(get("rem_prazo"))
            ant = pct(get("rem_saldo_port")) if tem_saldo else Decimal("0.00")
            codigo = montar_codigo(get, avisos, ref)
            bonus = calcular_bonus(operacao, parc)

            faixa_taxa = None
            if operacao in OPERACOES_COM_FLAT2:
                faixa_taxa = (pct(get("taxa_ini")), pct(get("taxa_fim")))

            registros.append(dict(
                tabela=tabela, operacao=operacao, codigo=codigo, pd=pd_, pa=pa_,
                flat=flat, parc=parc, ant=ant, bonus=bonus, faixa_taxa=faixa_taxa,
                descricao=f"{BANCO} | {convenio} | {operacao} | {tabela} | {codigo} | {pd_} - {pa_}X",
            ))
        except Exception as e:  # noqa
            motivo = ("valor numérico inválido em taxa/remuneração/ticket"
                      if isinstance(e, InvalidOperation) else str(e))
            registros.append(dict(erro=True, linha_xl=linha_xl, motivo=motivo,
                                  possivel_port="PORT" in norm(produto_txt)))
            erros.append(f"Linha {linha_xl} da planilha do banco (tabela '{tabela_txt}', "
                         f"produto '{produto_txt}'): {motivo}. Gravada com 0 em todos os campos.")
    return registros, erros + avisos


# ----------------------------------------------------------------------
# TABELA DE COMISSÕES (AD TOP ... AD ZERO)
# ----------------------------------------------------------------------
def tabela_ad(valor_base):
    """valor_base = remuneração (+ bônus quando aplicável) -> 5 valores AD."""
    vp = valor_base
    q = vp - vp * DESCONTO_VF
    saida = []
    for limite, fixo, deducao in FAIXAS_AD:
        for corte, v in DEGRAUS_AD:
            if q < corte:
                b = v
                break
        else:
            b = fixo if q < limite else q - deducao
        saida.append(arredonda_005(b))
    return saida


# ----------------------------------------------------------------------
# MONTAGEM DAS TRÊS PLANILHAS
# ----------------------------------------------------------------------
def gerar_abas(registros, convenio, vigencia):
    incluir_flat2 = any(r.get("operacao") in OPERACOES_COM_FLAT2 or r.get("possivel_port")
                        for r in registros)
    regras, ent_flat, ent_parc, ent_flat2, tab_flat, tab_flat2 = [], [], [], [], [], []
    for r in registros:
        if r.get("erro"):   # linha com erro: 0 em todos os campos, na mesma posição
            regras.append([0] * len(CAB_REGRAS))
            for destino in (ent_flat, ent_parc, ent_flat2):
                destino.append([0] * len(CAB_ENTIDADE))
            for destino in (tab_flat, tab_flat2):
                destino.append([0] * len(CAB_TABELA))
            continue
        base = BASES[r["operacao"]]
        taxa_de = taxa_ate = 0
        if r["faixa_taxa"]:
            taxa_de, taxa_ate = (ponto_sem_zeros(x) for x in r["faixa_taxa"])

        regras.append([
            0, vigencia, BANCO, r["operacao"], convenio, LINHA, 0, r["tabela"],
            r["codigo"], FORMALIZACAO, r["pd"], r["pa"], 0, 0, 0, 0, 0, 0,
            taxa_de, taxa_ate, r["descricao"], 0, 0, 0, 0])

        # ENTIDADE
        #  FLAT      : REM. A VISTA (sempre que o tipo é FLAT, usa a REM. A VISTA)
        #  PARCELADA : REM. A PRAZO (texto com vírgula)
        #  FLAT2     : REM. A VISTA SALDO PORT (número) - só se houver Port/Refin Port
        ent_flat.append([0, r["descricao"], vigencia, "FLAT", base["ent_flat"], f"{r['flat']:.2f}"])
        ent_parc.append([0, r["descricao"], vigencia, "PARCELADA", base["ent_parc"], virg(r["parc"])])
        ent_flat2.append([0, r["descricao"], vigencia, "FLAT2", base["ent_flat2"], numero_excel(r["ant"])])

        # TABELA
        #  FLAT  = tabela AD de (REM. A VISTA + BONUS)   [FLAT sempre pela REM. A VISTA]
        #  FLAT2 = tabela AD de (SALDO PORT [+ BONUS só no Refin da Portabilidade])
        v_flat = r["flat"] + r["bonus"]
        v_flat2 = r["ant"] + (r["bonus"] if r["operacao"] in OPERACOES_BONUS_NA_FLAT2 else 0)
        for destino, tipo, base_t, v in ((tab_flat, "FLAT", base["tab_flat"], v_flat),
                                         (tab_flat2, "FLAT2", base["tab_flat2"], v_flat2)):
            ad = [ponto_sem_zeros(x) for x in tabela_ad(v)]
            destino.append([0, r["descricao"], vigencia, tipo, base_t, 0, 0] + ad + [0] * 8)

    entidade = ent_flat + ent_parc + (ent_flat2 if incluir_flat2 else [])
    tabela = tab_flat + (tab_flat2 if incluir_flat2 else [])
    return regras, entidade, tabela, incluir_flat2


# ----------------------------------------------------------------------
# VALIDAÇÕES DO SCRIPT
# ----------------------------------------------------------------------
def validar(registros, origem, avisos):
    problemas = list(avisos)
    if len(registros) != len(origem["linhas"]):
        problemas.append(f"V1/V15: origem {len(origem['linhas'])} linhas x saída {len(registros)}.")
    validos = [r for r in registros if not r.get("erro")]
    vistos = {}
    for r in validos:
        vistos[r["descricao"]] = vistos.get(r["descricao"], 0) + 1
    for d, q in vistos.items():
        if q > 1:
            problemas.append(f"V13: linha duplicada ({q}x): {d}")
    for r in validos:
        if r["codigo"].count("PENSIONISTA") > 1:
            problemas.append(f"V10: PENSIONISTA repetido em {r['descricao']}")
        if r["bonus"] != calcular_bonus(r["operacao"], r["parc"]):
            problemas.append(f"V8: BONUS incoerente em {r['descricao']}")
    return problemas


# ----------------------------------------------------------------------
# GRAVAÇÃO
# ----------------------------------------------------------------------
def gravar(caminho, nome_aba, cabecalho, dados):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = nome_aba
    ws.append(cabecalho)
    for linha in dados:
        ws.append(linha)
    for c in ws[1]:
        c.font = Font(name="Arial", bold=True)
    for col, w in zip(ws.iter_cols(min_row=1, max_row=1), LARGURAS[nome_aba]):
        ws.column_dimensions[col[0].column_letter].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, dt.datetime):
                c.number_format = "dd/mm/yyyy"
    wb.save(caminho)


def destinos(pasta, convenio, vigencia):
    return {tipo: os.path.join(pasta, nome_arquivo(tipo, convenio, vigencia))
            for tipo in ("REGRAS", "ENTIDADE", "TABELA", "PRECIFICAÇÃO")}


# ----------------------------------------------------------------------
# PRECIFICAÇÃO (layout da aba Sugestão, com as fórmulas)
# ----------------------------------------------------------------------
def _num(d):
    return float(d)


def formula_ad(q, limite, fixo, deducao):
    """Mesma fórmula da aba Sugestão (AD TOP / AD PRIME / SUB AD / DIAMANTE / AD ZERO)."""
    f = lambda d: format(d.normalize(), "f")  # noqa: E731
    corpo = f"IF({q}<{f(limite)},{f(fixo)},{q}-{f(deducao)})"
    for corte, v in reversed(DEGRAUS_AD):
        corpo = f"IF({q}<{f(corte)},{f(v)},{corpo})"
    return f"=ROUND(({corpo})/0.05,0)*0.05"


def gerar_precificacao(caminho, registros, convenio, vigencia, incluir_flat2):
    """Planilha de precificação: colunas A-V iguais à aba Sugestão (FLAT, PARCELADA,
    BONUS... + VP, VF e AD TOP..AD ZERO por fórmula). Se houver Portabilidade/Refin da
    Portabilidade, um segundo bloco (FLAT2) com as mesmas fórmulas, ao lado."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sugestão"
    ws.sheet_view.showGridLines = False

    fino, medio = Side(style="thin"), Side(style="medium")
    azul = PatternFill("solid", fgColor="0070C0")
    preto = PatternFill("solid", fgColor="000000")
    vermelho = PatternFill("solid", fgColor="FF0000")
    cinza = PatternFill("solid", fgColor="D0CECE")
    roxo = PatternFill("solid", fgColor="7030A0")
    centro = Alignment(horizontal="center", vertical="center")

    def estilo(c, negrito=False, cor="000000", tam=8, fundo=None, borda=None, fmt=None, alin=centro):
        c.font = Font(name="Arial", size=tam, bold=negrito, color=cor)
        if fundo:
            c.fill = fundo
        if borda:
            c.border = borda
        if fmt:
            c.number_format = fmt
        c.alignment = alin

    # colunas: A-V (Sugestão) | W espaço | X-AG (FLAT2)
    cabecalhos = ["ID", "BANCO", "PRODUTO", "OPERAÇÃO", "FORMALIZAÇÃO", "CÓDIGO", "PRAZO DE",
                  "PRAZO ATÉ", "FLAT", "PARCELADA", "ANTECIPAÇÃO", "BONUS", "SEGURO",
                  "PRÉ-ADESÃO", "VP(<10%)", None, "VF-5% (>10%)", "AD TOP", "AD PRIME",
                  "SUB AD", "DIAMANTE", "AD ZERO"]
    cab2 = ["FLAT2", "BONUS", "VP(<10%)", None, "VF-5% (>10%)", "AD TOP", "AD PRIME",
            "SUB AD", "DIAMANTE", "AD ZERO"]          # X..AG
    ultima = 33 if incluir_flat2 else 22               # AG ou V

    # --- topo (linhas 2 e 3) ---
    ws.merge_cells("B2:I2")
    ws["B2"] = f'=CONCATENATE("{BANCO}"," - ",R2)'
    estilo(ws["B2"], True, tam=16)
    ws.merge_cells("O2:Q2")
    ws["O2"] = "CONVÊNIO - "
    estilo(ws["O2"], tam=9)
    ws["R2"] = convenio
    estilo(ws["R2"], tam=9)
    ws["G3"] = "VIGÊNCIA:"
    estilo(ws["G3"], True, alin=Alignment(horizontal="right", vertical="center"))
    ws["I3"] = vigencia
    estilo(ws["I3"], True, fmt="dd/mm/yyyy", alin=Alignment(horizontal="left", vertical="center"))
    ws.row_dimensions[2].height = 24.75

    # --- faixas da linha 4 identificando cada bloco ---
    ws.merge_cells("I4:V4")
    ws["I4"] = "FLAT  (REM. A VISTA)"
    estilo(ws["I4"], True, "FFFFFF", fundo=azul)
    if incluir_flat2:
        ws.merge_cells("X4:AG4")
        ws["X4"] = "FLAT2  (REM. A VISTA SALDO PORT)"
        estilo(ws["X4"], True, "FFFFFF", fundo=roxo)

    # --- cabeçalho (linha 5) ---
    def cab(col, texto):
        c = ws.cell(5, col, texto)
        if col <= 8:
            fundo, cor = preto, "FFFFFF"
        elif 15 <= col <= 17 or 26 <= col <= 28:
            fundo, cor = vermelho, "000000"
        elif col >= 24:
            fundo, cor = roxo, "FFFFFF"
        else:
            fundo, cor = azul, "FFFFFF"
        estilo(c, True, cor, fundo=fundo, borda=Border(left=fino, right=fino, top=medio, bottom=medio))

    for j, t in enumerate(cabecalhos, start=1):
        cab(j, t)
    if incluir_flat2:
        for j, t in enumerate(cab2, start=24):
            cab(j, t)

    borda = Border(left=fino, right=fino, top=fino, bottom=fino)
    bonus_flat2_ops = sorted(OPERACOES_BONUS_NA_FLAT2)

    # --- dados (a partir da linha 6) ---
    for i, r in enumerate(registros):
        n = 6 + i
        erro = r.get("erro")
        entradas = {
            2: 0 if erro else BANCO, 3: 0 if erro else r["tabela"], 4: 0 if erro else r["operacao"],
            5: 0 if erro else FORMALIZACAO, 6: 0 if erro else r["codigo"],
            7: 0 if erro else r["pd"], 8: 0 if erro else r["pa"],
            9: 0 if erro else _num(r["flat"]), 10: 0 if erro else _num(r["parc"]),
            12: 0 if erro else _num(r["bonus"]),
        }
        for col in range(1, ultima + 1):
            if col == 23:
                continue
            ws.cell(n, col).border = borda
            ws.cell(n, col).alignment = centro
            ws.cell(n, col).font = Font(name="Arial", size=8)
        for col, v in entradas.items():
            ws.cell(n, col, v)
        ws.cell(n, 9).number_format = "0.00"
        ws.cell(n, 10).number_format = "0.00"
        ws.cell(n, 12).number_format = "0.0"
        ws.cell(n, 9).fill = cinza

        # fórmulas da Sugestão (VP, 4,5%, VF e as cinco faixas AD)
        ws.cell(n, 15, f"=I{n}+K{n}+L{n}+M{n}")
        ws.cell(n, 16, f"=O{n}*4.5%")
        ws.cell(n, 17, f"=O{n}-P{n}")
        for k, (limite, fixo, deducao) in enumerate(FAIXAS_AD):
            c = ws.cell(n, 18 + k, formula_ad(f"Q{n}", limite, fixo, deducao))
            c.fill = cinza
        for col in range(15, 23):
            ws.cell(n, col).number_format = "0.00"

        if incluir_flat2:
            ws.cell(n, 24, 0 if erro else _num(r["ant"]))
            ws.cell(n, 24).number_format = "0.00"
            ws.cell(n, 24).fill = cinza
            cond = ",".join(f'$D{n}="{op}"' for op in bonus_flat2_ops)
            if len(bonus_flat2_ops) > 1:
                cond = f"OR({cond})"
            ws.cell(n, 25, f"=IF({cond},L{n},0)")
            ws.cell(n, 25).number_format = "0.0"
            ws.cell(n, 26, f"=X{n}+Y{n}")
            ws.cell(n, 27, f"=Z{n}*4.5%")
            ws.cell(n, 28, f"=Z{n}-AA{n}")
            for k, (limite, fixo, deducao) in enumerate(FAIXAS_AD):
                c = ws.cell(n, 29 + k, formula_ad(f"AB{n}", limite, fixo, deducao))
                c.fill = cinza
            for col in range(26, 34):
                ws.cell(n, col).number_format = "0.00"

    larg = {1: 2.9, 2: 7, 3: 9, 4: 23, 5: 14, 6: 44, 7: 8.9, 8: 9.6, 9: 9.7, 10: 10.3, 11: 12.1,
            12: 7, 13: 7.3, 14: 10.9, 15: 9, 16: 6, 17: 12, 18: 8, 19: 9, 20: 8, 21: 9.6,
            22: 8.5, 23: 2.5, 24: 9, 25: 8, 26: 9, 27: 6, 28: 12, 29: 8, 30: 9, 31: 8, 32: 9.6,
            33: 8.5}
    for col, w in larg.items():
        if col <= ultima:
            ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A6"
    ws.auto_filter.ref = f"A5:{get_column_letter(ultima)}{5 + len(registros)}"
    wb.calculation.fullCalcOnLoad = True      # o Excel recalcula as fórmulas ao abrir
    wb.save(caminho)


def processar(caminho, convenio, vigencia, pasta, origem=None):
    origem = origem or ler_origem(caminho)
    registros, avisos = montar_registros(origem, convenio)
    problemas = validar(registros, origem, avisos)
    regras, entidade, tabela, incluir_flat2 = gerar_abas(registros, convenio, vigencia)

    arquivos = destinos(pasta, convenio, vigencia)
    os.makedirs(pasta, exist_ok=True)
    gravar(arquivos["REGRAS"], "Regras", CAB_REGRAS, regras)
    gravar(arquivos["ENTIDADE"], "Entidade", CAB_ENTIDADE, entidade)
    gravar(arquivos["TABELA"], "Tabela", CAB_TABELA, tabela)
    gerar_precificacao(arquivos["PRECIFICAÇÃO"], registros, convenio, vigencia, incluir_flat2)

    por_op = {}
    for r in registros:
        if not r.get("erro"):
            por_op[r["operacao"]] = por_op.get(r["operacao"], 0) + 1
    return dict(erros=sum(1 for r in registros if r.get("erro")), arquivos=arquivos, linhas_origem=len(origem["linhas"]), regras=len(regras),
                entidade=len(entidade), tabela=len(tabela), por_op=por_op,
                flat2=incluir_flat2, problemas=problemas)


def texto_resumo(res):
    """Tela final: só arquivos gerados, pasta e validação (avisos só se houver)."""
    t = ["Arquivos gerados:"]
    t += [f"  {os.path.basename(p)}" for p in res["arquivos"].values()]
    t += ["", f"Pasta: {os.path.dirname(next(iter(res['arquivos'].values())))}", ""]
    if res["problemas"]:
        if res["erros"]:
            t += [f"ATENÇÃO: {res['erros']} linha(s) com erro foram gravadas com 0 em todos os "
                  "campos (REGRAS, ENTIDADE e TABELA). Corrija ou remova essas linhas antes de importar.", ""]
        t += ["ATENÇÃO - verificar:"] + [f"  - {p}" for p in res["problemas"][:15]]
        if len(res["problemas"]) > 15:
            t.append(f"  ... e mais {len(res['problemas']) - 15}")
    else:
        t.append("Validações OK (sem pendências).")
    return "\n".join(t)


# ----------------------------------------------------------------------
# JANELAS (tkinter)
# ----------------------------------------------------------------------
def janela_nomeamento(raiz, caminho, origem):
    """Caixa para escolher convênio, data e pasta; mostra o nome dos arquivos."""
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    empregadores = valores_distintos(origem, "empregador")
    data_arq = data_inicio_arquivo(origem)
    resultado = {}

    jan = tk.Toplevel(raiz)
    jan.title("DIGIO - Nomear arquivos")
    jan.resizable(False, False)
    frm = ttk.Frame(jan, padding=14)
    frm.grid(sticky="nsew")

    ttk.Label(frm, text=f"Planilha: {os.path.basename(caminho)}", wraplength=480,
              font=("Segoe UI", 9, "bold")).grid(row=0, column=0, columnspan=3, sticky="w")

    ttk.Label(frm, text="Convênio:").grid(row=1, column=0, sticky="w", pady=(12, 2))
    var_conv = tk.StringVar(value=empregadores[0] if empregadores else "")
    ttk.Combobox(frm, textvariable=var_conv, values=empregadores or ["INSS"], width=32
                 ).grid(row=1, column=1, sticky="w", pady=(12, 2))

    ttk.Label(frm, text="Data (vigência):").grid(row=2, column=0, sticky="w", pady=2)
    hoje = dt.date.today()
    var_data = tk.StringVar(value=f"{hoje:%d/%m/%Y}")
    ttk.Entry(frm, textvariable=var_data, width=14).grid(row=2, column=1, sticky="w", pady=2)
    dica = f"dd/mm/aaaa   (início no arquivo do banco: {data_arq:%d/%m/%Y})" if data_arq else "dd/mm/aaaa"
    ttk.Label(frm, text=dica, foreground="#666666").grid(row=2, column=2, sticky="w", padx=8)

    ttk.Label(frm, text="Pasta de saída:").grid(row=3, column=0, sticky="w", pady=2)
    var_pasta = tk.StringVar(value=os.path.dirname(os.path.abspath(caminho)))
    ttk.Entry(frm, textvariable=var_pasta, width=48).grid(row=3, column=1, columnspan=2, sticky="w", pady=2)

    def escolher_pasta():
        p = filedialog.askdirectory(parent=jan, initialdir=var_pasta.get())
        if p:
            var_pasta.set(p)

    ttk.Button(frm, text="Escolher...", command=escolher_pasta).grid(row=3, column=3, padx=4)

    if len(empregadores) > 1:
        ttk.Label(frm, foreground="#B00020", wraplength=480,
                  text=f"Atenção: a planilha tem {len(empregadores)} empregadores "
                       f"({', '.join(empregadores[:4])}). Todas as linhas serão gravadas "
                       "com o convênio escolhido."
                  ).grid(row=4, column=0, columnspan=4, sticky="w", pady=(8, 0))

    var_prev = tk.StringVar()
    ttk.Label(frm, text="Arquivos que serão gerados:").grid(row=5, column=0, columnspan=3,
                                                            sticky="w", pady=(12, 2))
    ttk.Label(frm, textvariable=var_prev, font=("Consolas", 9)).grid(row=6, column=0, columnspan=4,
                                                                     sticky="w")

    def ler_data():
        try:
            return dt.datetime.strptime(var_data.get().strip(), "%d/%m/%Y")
        except ValueError:
            return None

    def atualizar(*_):
        d = ler_data()
        if not var_conv.get().strip() or d is None:
            var_prev.set("(informe o convênio e uma data válida)")
            return
        var_prev.set("\n".join(os.path.basename(p) for p in
                               destinos("", var_conv.get().strip(), d).values()))

    var_conv.trace_add("write", atualizar)
    var_data.trace_add("write", atualizar)
    atualizar()

    def gerar():
        d = ler_data()
        conv = var_conv.get().strip()
        if not conv:
            messagebox.showwarning("DIGIO", "Informe o convênio.", parent=jan)
            return
        if d is None:
            messagebox.showwarning("DIGIO", "Data inválida. Use dd/mm/aaaa.", parent=jan)
            return
        resultado.update(convenio=conv, vigencia=d, pasta=var_pasta.get().strip())
        jan.destroy()

    botoes = ttk.Frame(frm)
    botoes.grid(row=7, column=0, columnspan=4, sticky="e", pady=(14, 0))
    ttk.Button(botoes, text="Gerar arquivos", command=gerar).grid(row=0, column=0, padx=4)
    ttk.Button(botoes, text="Cancelar", command=jan.destroy).grid(row=0, column=1)

    jan.lift()
    jan.attributes("-topmost", True)
    jan.grab_set()
    raiz.wait_window(jan)
    return resultado or None


def executar_janelas():
    import tkinter as tk
    from tkinter import filedialog, messagebox

    raiz = tk.Tk()
    raiz.withdraw()
    try:
        caminho = filedialog.askopenfilename(
            parent=raiz, title="Selecione a planilha de condições comerciais do banco DIGIO",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")])
        if not caminho:
            return
        try:
            origem = ler_origem(caminho)
        except Exception as e:  # noqa
            messagebox.showerror("DIGIO", f"Não foi possível ler a planilha:\n\n{e}")
            return
        dados = janela_nomeamento(raiz, caminho, origem)
        if not dados:
            return
        existentes = [os.path.basename(p) for p in
                      destinos(dados["pasta"], dados["convenio"], dados["vigencia"]).values()
                      if os.path.exists(p)]
        if existentes and not messagebox.askyesno(
                "DIGIO", "Estes arquivos já existem e serão substituídos:\n\n"
                         + "\n".join(existentes) + "\n\nContinuar?"):
            return
        try:
            res = processar(caminho, dados["convenio"], dados["vigencia"], dados["pasta"], origem)
        except Exception as e:  # noqa
            messagebox.showerror("DIGIO", f"Erro na conversão:\n\n{e}")
            return
        (messagebox.showwarning if res["problemas"] else messagebox.showinfo)(
            "DIGIO - Conversão concluída", texto_resumo(res))
    finally:
        raiz.destroy()


# ----------------------------------------------------------------------
# EXECUÇÃO
# ----------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Converte condições comerciais DIGIO em REGRAS/ENTIDADE/TABELA.")
    ap.add_argument("arquivo", nargs="?", help="planilha do banco (.xlsx). Sem argumento: abre as janelas.")
    ap.add_argument("--convenio", help="convênio (padrão: NOME EMPREGADOR da planilha)")
    ap.add_argument("--vigencia", help="dd/mm/aaaa (padrão: hoje)")
    ap.add_argument("--pasta", help="pasta de saída (padrão: a da planilha)")
    args = ap.parse_args()

    if not args.arquivo:
        try:
            import tkinter  # noqa: F401
        except ImportError:
            print("tkinter não está disponível. Use:  python converter_digio.py arquivo.xlsx "
                  "--convenio INSS --vigencia dd/mm/aaaa")
            sys.exit(1)
        executar_janelas()
        return

    origem = ler_origem(args.arquivo)
    convenio = args.convenio or (valores_distintos(origem, "empregador") or ["SEM_CONVENIO"])[0]
    if args.vigencia:
        vigencia = dt.datetime.strptime(args.vigencia, "%d/%m/%Y")
    else:
        h = dt.date.today()
        vigencia = dt.datetime(h.year, h.month, h.day)
    pasta = args.pasta or os.path.dirname(os.path.abspath(args.arquivo))
    print(texto_resumo(processar(args.arquivo, convenio, vigencia, pasta, origem)))


if __name__ == "__main__":
    main()
