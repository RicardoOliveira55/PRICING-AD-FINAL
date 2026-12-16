#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
============================================================
CONVERSOR DAYCOVAL  ->  REGRAS / ENTIDADE / TABELA / PRECIFICAÇÃO
Mesmo padrão do conversor DIGIO (entrada, nomeação e arquivos de saída);
as regras de leitura/extração são as particulares do DAYCOVAL.
============================================================

COMO USAR
---------
Execute o arquivo (duplo clique ou  python converter_daycoval.py ):

  1) abre a janela para ESCOLHER a planilha de tabelas do banco;
  2) abre a janela para NOMEAR os arquivos: escolha o convênio e a data
     (vigência) e a pasta de saída;
  3) gera 4 arquivos separados, no padrão de importação do sistema:

        REGRAS_DAYCOVAL_<CONVENIO>_<AAAAMMDD>.xlsx
        ENTIDADE_DAYCOVAL_<CONVENIO>_<AAAAMMDD>.xlsx
        TABELA_DAYCOVAL_<CONVENIO>_<AAAAMMDD>.xlsx
        PRECIFICAÇÃO_DAYCOVAL_<CONVENIO>_<AAAAMMDD>.xlsx   (4 abas: Precificação, Regras,
                                                            Entidade e Tabela, ligadas por
                                                            fórmula: edite a Precificação e as
                                                            demais abas atualizam sozinhas)

     Ex.: ENTIDADE_DAYCOVAL_GOV_RJ_20261211.xlsx

Regras do Daycoval mantidas:
  * as tabelas são localizadas pelos cabeçalhos TAXA / PRAZO / À VISTA / DIFERIDO,
    em qualquer posição (sem colunas fixas);
  * PRODUTO (NORMAL, FLEX n, Tabelão NK, M.I, AUMENTO, ESPÉCIE 32/92, ESPECIAL,
    RECUP, SO PORT), OPERAÇÃO, CÓDIGO + TAXA, PRAZO DE/ATÉ e comissões;
  * ENTIDADE: bloco FLAT (À VISTA) e, se houver remuneração DIFERIDA, o bloco PARCELADA
    com todas as linhas duplicadas;
  * TABELA: escala AD TOP ... AD ZERO calculada sobre o FLAT.

Uso por linha de comando (sem janelas):

  python converter_daycoval.py "arquivo.xlsx" --convenio GOV_RJ --vigencia 11/12/2026 --pasta saida

Requisito:  pip install openpyxl     (tkinter já vem com o Python do Windows)
Arquivo auxiliar (mesma pasta do script/.exe): convenios.json (lista de convênios do sistema)
"""

import argparse
import datetime as dt
import json
import os
import re
import sys
import unicodedata
from collections import OrderedDict, defaultdict
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------
# CONFIGURAÇÕES
# ----------------------------------------------------------------------
BANCO = "DAYCOVAL"
FORMALIZACAO = "INDIFERENTE"

# Operação -> Linha / Base (regras do banco, iguais às fórmulas da aba Sugestão)
OPS_CONSIGNADO = {"NOVO", "REFINANCIAMENTO", "REFIN DA PORTABILIDADE", "PORTABILIDADE", "RECOMPRA"}
OPS_LIQUIDO = {"NOVO", "REFINANCIAMENTO", "REFIN DA PORTABILIDADE", "RECOMPRA", "CARTÃO",
               "CARTÃO COM SAQUE", "CARTÃO SEM SAQUE", "SAQUE COMPLEMENTAR"}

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

RE_COD_CELULA = re.compile(r"^\s*(?:TABELA\s*\d*\s*-\s*)?(\d{5,})\b", re.I)
COLUNAS = ["BANCO", "PRODUTO", "OPERAÇÃO", "FORMALIZAÇÃO", "CÓDIGO + TAXA",
           "PRAZO DE", "PRAZO ATÉ", "À VISTA", "DIFERIDO"]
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


def ponto_sem_zeros(d):
    """1.8 / 0.65 / 0 (ponto decimal, sem zeros à direita)."""
    if d == 0:
        return "0"
    return format(d.normalize(), "f")


def arredonda_005(x):
    """ROUND(x/0,05;0)*0,05 do Excel (meio sempre para cima)."""
    return (x / Decimal("0.05")).quantize(Decimal(1), rounding=ROUND_HALF_UP) * Decimal("0.05")


def nome_arquivo(tipo, convenio, vigencia):
    """Padrão do sistema:  ENTIDADE_DAYCOVAL_GOV_RJ_20261211.xlsx"""
    conv = re.sub(r'[\\/:*?"<>|]', "", convenio).strip().upper()
    conv = re.sub(r"\s+", "_", conv)
    return f"{tipo}_{BANCO}_{conv}_{vigencia:%Y%m%d}.xlsx"


# ----------------------------------------------------------------------
# LEITURA DA PLANILHA DO DAYCOVAL  (regras de extração PARTICULARES do banco)
# ----------------------------------------------------------------------
# utilidades
def limpa(v):
    """Texto em maiúsculas, sem NBSP/TAB/asteriscos e com espaços normalizados."""
    if v is None:
        return ""
    s = str(v).replace("\xa0", " ").replace("\t", " ").replace("*", "")
    return re.sub(r"\s+", " ", s).strip().upper()


def dc_vazio(v):
    return limpa(v) in ("", "-")


def eh_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def eh_codigo(v):
    return isinstance(v, str) and bool(RE_COD_CELULA.match(v.replace("\xa0", " ")))


def dc_codigo(v):
    m = RE_COD_CELULA.match(str(v).replace("\xa0", " "))
    return m.group(1) if m else ""


def taxa_fmt(v):
    if eh_num(v):
        return f"{v * 100:.2f}".replace(".", ",") + "%"
    return re.sub(r"\s*(PB|PL)\b", "", limpa(v)).strip()


def comissao_fmt(v):
    if dc_vazio(v):
        return ""
    if isinstance(v, str):
        s = re.sub(r"(PB|PL|%)", "", limpa(v)).replace(",", ".").strip()
        try:
            v = float(s) / 100
        except ValueError:
            return ""
    s = f"{v * 100:.2f}".rstrip("0")
    if s.endswith("."):
        s += "0"
    return s.replace(".", ",")


def prazo_de_ate(v):
    if eh_num(v):
        return int(v), int(v)
    m = re.match(r"\s*(\d+)\s*(?:A|À|-|ATÉ)\s*(\d+)", limpa(v), re.I)
    if m:
        return int(m.group(1)), int(m.group(2))
    return limpa(v), limpa(v)


# =============================================== classificação de produto
def info_titulo(nome):
    """Extrai (idx, k, tags) do texto do título.
    idx  = nº do DIG - 1 (None se não houver)   k = '30K' etc.   tags = sufixos."""
    n = limpa(nome)
    n = re.sub(r"\bTABELA\s*\d+\b", " ", n)
    n = re.sub(r"\d{5,}", " ", n, count=1)
    n = n.replace("32/92", " ESP3292 ")

    tags = []
    if re.search(r"S[OÓ] ?PORT", n):
        tags.append("SO PORT")
    if "RECUP" in n:
        tags.append("RECUP")
    if "M.I" in n or re.search(r"\bMI\b", n):
        tags.append("M.I")
    if "AUMENTO" in n:
        tags.append("AUMENTO")
    if "ESP3292" in n or "ESPÉCIE" in n or "ESPECIE" in n:
        tags.append("32/92")
    if "ESPECIAL" in n:
        tags.append("ESPECIAL")

    mk = re.search(r"\b(\d+)\s*K\b", n)
    k = f"{mk.group(1)}K" if mk else None
    if mk:
        n = n.replace(mk.group(0), " ")

    idx = None
    m = (re.search(r"(\d+)\s*-?\s*DIG", n) or re.search(r"DIG\w*\s*-?\s*(\d+)", n)
         or re.search(r"(?<![\d,./])\b(\d{1,2})\b(?![\d,./%])", n))
    if m:
        idx = int(m.group(1)) - 1
    return idx, k, tuple(tags)


def montar_produto(titulo, contador):
    idx, k, tags = info_titulo(titulo)
    if k:
        return f"NORMAL - {k}"
    if "SO PORT" in tags:
        return "NORMAL - SO PORT"
    if idx is None:                       # sem DIG: segue a sequência por tipo
        idx = contador[tags]
        contador[tags] += 1
    base = "NORMAL" if idx <= 0 else f"FLEX {idx}"
    sufixo = [t for t in tags if t != "32/92"]
    if "32/92" in tags:
        return "ESPÉCIE 32/92" if idx <= 0 else f"{base} - 32/92"
    return base + "".join(f" - {t}" for t in sufixo)


def dc_operacao(titulo):
    n = limpa(titulo)
    if "TRANS" in n:
        return "RECOMPRA"
    refin = "RFN" in n or "REFIN" in n
    if refin and "PORT" in n:
        return "REFIN DA PORTABILIDADE"
    if refin or "RECUP" in n:
        return "REFINANCIAMENTO"
    if "PORT" in n:
        return "PORTABILIDADE"
    return "NOVO"


# ============================================================== detecção
def achar_cabecalhos(ws):
    """Retorna [(linha, col_taxa, col_prazo, col_vista, col_dif)]"""
    out = []
    for row in ws.iter_rows():
        for c in row:
            if limpa(c.value) != "TAXA":
                continue
            r, col = c.row, c.column
            cols = {}
            for cc in range(col + 1, min(col + 9, ws.max_column + 1)):
                t = limpa(ws.cell(r, cc).value)
                if t == "TAXA":
                    break
                for chave, pal in (("prazo", "PRAZO"), ("vista", "VISTA"), ("dif", "DIFERIDO")):
                    if chave not in cols and pal in t:
                        cols[chave] = cc
            if len(cols) == 3:
                out.append((r, col, cols["prazo"], cols["vista"], cols["dif"]))
    return out


def ler_blocos(ws):
    blocos = []
    for (r, ct, cp, cv, cd) in achar_cabecalhos(ws):
        v = lambda rr, cc: ws.cell(rr, cc).value
        ccod = ct - 1
        tipo_b = ccod >= 1 and eh_codigo(v(r + 1, ccod))

        if tipo_b:
            entradas = []
            rr = r + 1
            while rr <= ws.max_row:
                cod, tx = v(rr, ccod), v(rr, ct)
                linha = (tx, v(rr, cp), v(rr, cv), v(rr, cd))
                if eh_codigo(cod):
                    entradas.append({"titulo": cod, "linhas": [linha]})
                elif dc_vazio(cod) and eh_num(tx) and entradas:
                    entradas[-1]["linhas"].append(linha)
                else:
                    break
                rr += 1
            blocos.append({"tipo": "B", "col": ct, "row": r, "entradas": entradas})
        else:
            titulos, rr = [], r - 1
            while rr >= 1 and eh_codigo(v(rr, ct)):
                titulos.insert(0, v(rr, ct)); rr -= 1
            linhas, rr = [], r + 1
            while rr <= ws.max_row and eh_num(v(rr, ct)):
                linhas.append((v(rr, ct), v(rr, cp), v(rr, cv), v(rr, cd)))
                rr += 1
            blocos.append({"tipo": "A", "col": ct, "row": r, "titulos": titulos,
                           "linhas": linhas, "off": (cp - ct, cv - ct, cd - ct)})

    # Tabelas SEM linha de cabeçalho (título + valores direto), na mesma coluna
    # de um bloco A anterior: reaproveita as posições de PRAZO/À VISTA/DIFERIDO.
    usados = set()
    for b in blocos:
        if b["tipo"] == "A":
            usados.update((t_r, b["col"]) for t_r in range(b["row"] - len(b["titulos"]), b["row"]))
        else:
            usados.update((b["row"] + 1 + i, b["col"] - 1) for i in range(60))
    for b in [x for x in blocos if x["tipo"] == "A"]:
        col, (op_, ov_, od_) = b["col"], b["off"]
        rr = 1
        while rr <= ws.max_row:
            if eh_codigo(ws.cell(rr, col).value) and (rr, col) not in usados \
                    and not eh_codigo(ws.cell(rr - 1, col).value):
                t_ini, titulos = rr, []
                while rr <= ws.max_row and eh_codigo(ws.cell(rr, col).value):
                    titulos.append(ws.cell(rr, col).value); usados.add((rr, col)); rr += 1
                if eh_num(ws.cell(rr, col).value):
                    linhas = []
                    while rr <= ws.max_row and eh_num(ws.cell(rr, col).value):
                        linhas.append((ws.cell(rr, col).value, ws.cell(rr, col + op_).value,
                                       ws.cell(rr, col + ov_).value, ws.cell(rr, col + od_).value))
                        rr += 1
                    if not any(x["tipo"] == "A" and x["col"] == col and x["titulos"] == titulos
                               for x in blocos):
                        blocos.append({"tipo": "A", "col": col, "row": t_ini + len(titulos),
                                       "titulos": titulos, "linhas": linhas,
                                       "off": (op_, ov_, od_)})
            else:
                rr += 1
    blocos.sort(key=lambda b: (b["col"], b["row"]))
    return blocos


# ============================================================= montagem
def linha_saida(prod, op, cods, taxa, prazo, av, df):
    pd_, pa_ = prazo_de_ate(prazo)
    return [BANCO, prod, op, FORMALIZACAO,
            f"{' / '.join(cods)} - TAXA {taxa_fmt(taxa)}", pd_, pa_,
            comissao_fmt(av), comissao_fmt(df)]


def processar_aba(ws, avisos):
    saida, codigos_usados = [], set()
    contador = defaultdict(int)
    blocos = ler_blocos(ws)

    for b in blocos:
        if b["tipo"] == "A":
            if not b["titulos"] or not b["linhas"]:
                avisos.append(f"[{ws.title}] bloco em {ws.cell(b['row'], b['col']).coordinate} "
                              f"sem título/linhas — ignorado.")
                continue
            # produto: do título que tiver DIG; senão do primeiro
            ref = next((t for t in b["titulos"] if info_titulo(t)[0] is not None
                        or info_titulo(t)[1]), b["titulos"][0])
            prod = montar_produto(ref, contador)
            grupos = OrderedDict()
            for t in b["titulos"]:
                grupos.setdefault(dc_operacao(t), []).append(dc_codigo(t))
            ops = list(grupos)
            if "NOVO" in grupos and "RECOMPRA" in grupos and \
                    len(grupos["NOVO"]) != len(grupos["RECOMPRA"]):
                avisos.append(
                    f"[{ws.title}] {ws.cell(b['row'], b['col']).coordinate}: "
                    f"NOVO tem {len(grupos['NOVO'])} código(s) e RECOMPRA "
                    f"{len(grupos['RECOMPRA'])} — confira se algum título foi "
                    f"classificado errado: {', '.join(dc_codigo(t) + ' ' + limpa(t)[7:40] for t in b['titulos'])}")
            for op, cods in grupos.items():
                codigos_usados.update(cods)
                for tx, pz, av, df in b["linhas"]:
                    saida.append(linha_saida(prod, op, cods, tx, pz, av, df))
        else:
            for e in b["entradas"]:
                cod = dc_codigo(e["titulo"])
                codigos_usados.add(cod)
                prod = montar_produto(e["titulo"], contador)
                op = dc_operacao(e["titulo"])
                for tx, pz, av, df in e["linhas"]:
                    saida.append(linha_saida(prod, op, [cod], tx, pz, av, df))

    # conferência: todo código visto na aba precisa ter virado linha
    todos = {dc_codigo(c.value) for row in ws.iter_rows() for c in row if eh_codigo(c.value)}
    faltando = sorted(todos - codigos_usados)
    if faltando:
        avisos.append(f"[{ws.title}] códigos encontrados mas NÃO transcritos: {', '.join(faltando)}")
    return saida


def dc_extrair(wb, avisos):
    todas = []
    for ws in wb.worksheets:
        linhas = processar_aba(ws, avisos)
        if linhas:
            todas.extend(linhas)
        else:
            avisos.append(f"Aba '{ws.title}' sem tabelas de consignado — ignorada.")
    return todas





# ----------------------------------------------------------------------
# LEITURA DA PLANILHA DO BANCO
# ----------------------------------------------------------------------
def ler_origem(caminho):
    """Abre a planilha do Daycoval e devolve {'linhas', 'avisos'} (linhas já extraídas)."""
    wb = openpyxl.load_workbook(caminho, data_only=True)
    avisos = []
    linhas = dc_extrair(wb, avisos)
    if not linhas:
        raise ValueError("Não encontrei tabelas de consignado do Daycoval na planilha "
                         "(cabeçalhos TAXA / PRAZO / À VISTA / DIFERIDO).")
    return {"linhas": linhas, "avisos": avisos}


# ----------------------------------------------------------------------
# REGRAS DE NEGÓCIO DO SCRIPT
# ----------------------------------------------------------------------
def linha_do_tipo(op):
    if op == "SAQUE COMPLEMENTAR":
        return "SAQUE EM CARTÃO"
    return "CONSIGNADO" if op in OPS_CONSIGNADO else "CARTÃO"


def descricao_regra(convenio, op, produto, codigo, formal, pd_, pa_):
    """Banco | Convênio | Operação | Produto | Código+Taxa [| Formalização] | prazo X"""
    d = f"{BANCO} | {convenio} | {op} | {produto} | {codigo}"
    if formal != FORMALIZACAO:
        d += f" | {formal}"
    return f"{d} | {pd_} - {pa_}X"


def montar_registros(origem, convenio):
    """Converte todas as linhas extraídas. Linha com erro NÃO interrompe: vira um
    registro de erro, gravado com 0 em todos os campos (e listado no aviso final)."""
    registros, erros = [], []
    for n, (banco, prod, op, formal, cod, pd_, pa_, vista, dif) in enumerate(origem["linhas"], 1):
        try:
            if not isinstance(pd_, int) or not isinstance(pa_, int):
                raise ValueError(f"prazo não reconhecido ({pd_} / {pa_})")
            flat = dec(vista) if not vazio(vista) else None
            parc = dec(dif) if not vazio(dif) else None
            registros.append(dict(
                produto=prod, operacao=op, formal=formal, codigo=cod, pd=pd_, pa=pa_,
                flat=flat, parc=parc,
                flat_txt=str(vista).replace(",", ".") if flat is not None else None,
                parc_txt=str(dif).replace(",", ".") if parc is not None else None,
                linha=linha_do_tipo(op), base="LIQUIDO" if op in OPS_LIQUIDO else "BRUTO",
                descricao=descricao_regra(convenio, op, prod, cod, formal, pd_, pa_)))
        except Exception as e:  # noqa
            motivo = ("valor numérico inválido em À VISTA/DIFERIDO"
                      if isinstance(e, InvalidOperation) else str(e))
            registros.append(dict(erro=True, linha_n=n, motivo=motivo))
            erros.append(f"Linha {n} extraída ({prod} | {op} | {cod}): {motivo}. "
                         "Gravada com 0 em todos os campos.")
    return registros, erros + origem["avisos"]


# ----------------------------------------------------------------------
# TABELA DE COMISSÕES (AD TOP ... AD ZERO)
# ----------------------------------------------------------------------
def tabela_ad(valor_base):
    """valor_base = remuneração FLAT (+ bônus, se houver) -> 5 valores AD."""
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
    incluir_parcelada = any(r.get("parc") is not None for r in registros if not r.get("erro"))
    regras, ent_flat, ent_parc, tab_flat = [], [], [], []
    for r in registros:
        if r.get("erro"):   # linha com erro: 0 em todos os campos, na mesma posição
            regras.append([0] * len(CAB_REGRAS))
            ent_flat.append([0] * len(CAB_ENTIDADE))
            ent_parc.append([0] * len(CAB_ENTIDADE))
            tab_flat.append([0] * len(CAB_TABELA))
            continue
        regras.append([
            0, vigencia, BANCO, r["operacao"], convenio, r["linha"], 0, r["produto"],
            r["codigo"], r["formal"], r["pd"], r["pa"], 0, 0, 0, 0, 0, 0,
            0, 0, r["descricao"], 0, 0, 0, 0])

        # ENTIDADE
        #  FLAT      : À VISTA (texto com ponto)
        #  PARCELADA : DIFERIDO (texto com ponto) - só se alguma linha tiver diferido;
        #              nesse caso TODAS as linhas são duplicadas (vazio onde não há diferido)
        ent_flat.append([0, r["descricao"], vigencia, "FLAT", r["base"], r["flat_txt"]])
        ent_parc.append([0, r["descricao"], vigencia, "PARCELADA", r["base"], r["parc_txt"]])

        # TABELA: escala AD sobre o FLAT (À VISTA)
        ad = [ponto_sem_zeros(x) for x in tabela_ad(r["flat"] or Decimal(0))]
        tab_flat.append([0, r["descricao"], vigencia, "FLAT", r["base"], 0, 0] + ad + [0] * 8)

    entidade = ent_flat + (ent_parc if incluir_parcelada else [])
    return regras, entidade, tab_flat, incluir_parcelada


# ----------------------------------------------------------------------
# VALIDAÇÕES DO SCRIPT
# ----------------------------------------------------------------------
def validar(registros, origem, avisos):
    problemas = list(avisos)
    if len(registros) != len(origem["linhas"]):
        problemas.append(f"V1: extraídas {len(origem['linhas'])} linhas x saída {len(registros)}.")
    validos = [r for r in registros if not r.get("erro")]
    vistos = {}
    for r in validos:
        vistos[r["descricao"]] = vistos.get(r["descricao"], 0) + 1
    for d, q in vistos.items():
        if q > 1:
            problemas.append(f"V13: linha duplicada ({q}x): {d}")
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
    return None if d is None else float(d)


def formula_ad(q, limite, fixo, deducao):
    """Mesma fórmula da aba Sugestão (AD TOP / AD PRIME / SUB AD / DIAMANTE / AD ZERO)."""
    f = lambda d: format(d.normalize(), "f")  # noqa: E731
    corpo = f"IF({q}<{f(limite)},{f(fixo)},{q}-{f(deducao)})"
    for corte, v in reversed(DEGRAUS_AD):
        corpo = f"IF({q}<{f(corte)},{f(v)},{corpo})"
    return f"=ROUND(({corpo})/0.05,0)*0.05"


def gerar_precificacao(caminho, registros, convenio, vigencia, incluir_parcelada, regras):
    """Planilha de precificação com 4 abas:
      Precificação : colunas A-V iguais à antiga aba Sugestão (FLAT, PARCELADA, BONUS...
                     + VP, VF e AD TOP..AD ZERO por fórmula).
      Regras / Entidade / Tabela : ligadas por fórmula à Precificação - alterando FLAT,
                     PARCELADA, BONUS (ou produto, código, prazos...) elas se atualizam."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Precificação"
    ws.sheet_view.showGridLines = False

    fino, medio = Side(style="thin"), Side(style="medium")
    azul = PatternFill("solid", fgColor="0070C0")
    vermelho = PatternFill("solid", fgColor="FF0000")
    cinza = PatternFill("solid", fgColor="D0CECE")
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

    cabecalhos = ["ID", "BANCO", "PRODUTO", "OPERAÇÃO", "FORMALIZAÇÃO", "CÓDIGO + TAXA", "PRAZO DE",
                  "PRAZO ATÉ", "FLAT", "PARCELADA", "ANTECIPAÇÃO", "BONUS", "SEGURO",
                  "PRÉ-ADESÃO", "VP(<10%)", None, "VF-5% (>10%)", "AD TOP", "AD PRIME",
                  "SUB AD", "DIAMANTE", "AD ZERO"]
    ultima = 22                                          # coluna V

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

    # --- faixa da linha 4 ---
    ws.merge_cells("I4:V4")
    ws["I4"] = "FLAT  (À VISTA)"
    estilo(ws["I4"], True, "FFFFFF", fundo=azul)

    # --- cabeçalho (linha 5) ---
    for j, t in enumerate(cabecalhos, start=1):
        c = ws.cell(5, j, t)
        fundo, cor = (vermelho, "000000") if 15 <= j <= 17 else (azul, "FFFFFF")
        estilo(c, True, cor, fundo=fundo, borda=Border(left=fino, right=fino, top=medio, bottom=medio))

    borda = Border(left=fino, right=fino, top=fino, bottom=fino)

    # --- dados (a partir da linha 6) ---
    for i, r in enumerate(registros):
        n = 6 + i
        erro = r.get("erro")
        entradas = {
            2: 0 if erro else BANCO, 3: 0 if erro else r["produto"], 4: 0 if erro else r["operacao"],
            5: 0 if erro else r["formal"], 6: 0 if erro else r["codigo"],
            7: 0 if erro else r["pd"], 8: 0 if erro else r["pa"],
            9: 0 if erro else _num(r["flat"]), 10: 0 if erro else _num(r["parc"]),
        }
        for col in range(1, ultima + 1):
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

    larg = {1: 2.9, 2: 10, 3: 16, 4: 23, 5: 14, 6: 52, 7: 8.9, 8: 9.6, 9: 9.7, 10: 10.3, 11: 12.1,
            12: 7, 13: 7.3, 14: 10.9, 15: 9, 16: 6, 17: 12, 18: 8, 19: 9, 20: 8, 21: 9.6, 22: 8.5}
    for col, w in larg.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A6"
    ws.auto_filter.ref = f"A5:{get_column_letter(ultima)}{5 + len(registros)}"

    # ------------------------------------------------------------------
    # ABAS LIGADAS: Regras / Entidade / Tabela (fórmulas -> Precificação)
    # Linha com erro (PRODUTO = 0 na Precificação) continua saindo com 0 em todos os campos;
    # se você preencher a linha na Precificação, as fórmulas passam a valer.
    # ------------------------------------------------------------------
    P = "'Precificação'!"
    total = len(registros)

    def sob(n, expr):
        return f"=IF({P}$C{n}=0,0,{expr})"

    def aba(nome, cabecalho):
        w = wb.create_sheet(nome)
        w.append(cabecalho)
        for c in w[1]:
            c.font = Font(name="Arial", bold=True)
        for col, wd in zip(w.iter_cols(min_row=1, max_row=1), LARGURAS[nome]):
            w.column_dimensions[col[0].column_letter].width = wd
        w.freeze_panes = "A2"
        return w

    def datas(w, colunas, ate):
        for col in colunas:
            for r in range(2, ate + 1):
                w.cell(r, col).number_format = "dd/mm/yyyy;dd/mm/yyyy;0"   # linha com erro mostra 0

    liquido = ",".join(f'{P}$D{{n}}="{o}"' for o in
                       ("NOVO", "REFINANCIAMENTO", "REFIN DA PORTABILIDADE", "RECOMPRA"))

    def base_f(n):
        return f'IF(OR({liquido.format(n=n)}),"LIQUIDO","BRUTO")'

    def fator_txt(col, n):
        c = f"{P}{col}{n}"
        return (f'IF({c}="","",SUBSTITUTE(IF(ROUND({c},1)=ROUND({c},2),'
                f'FIXED({c},1,TRUE),FIXED({c},2,TRUE)),",","."))')

    # REGRAS
    wr = aba("Regras", CAB_REGRAS)
    for i, linha in enumerate(regras):
        n = 6 + i
        row = list(linha)
        row[1] = sob(n, f"{P}$I$3")
        row[2] = sob(n, f"{P}B{n}")
        row[3] = sob(n, f"{P}D{n}")
        row[4] = sob(n, f"{P}$R$2")
        row[5] = sob(n, f'IF({P}D{n}="SAQUE COMPLEMENTAR","SAQUE EM CARTÃO",'
                        f'IF(OR({liquido.format(n=n)},{P}D{n}="PORTABILIDADE"),"CONSIGNADO","CARTÃO"))')
        row[7] = sob(n, f"{P}C{n}")
        row[8] = sob(n, f"{P}F{n}")
        row[9] = sob(n, f"{P}E{n}")
        row[10] = sob(n, f"{P}G{n}")
        row[11] = sob(n, f"{P}H{n}")
        row[20] = sob(n, f'{P}B{n}&" | "&{P}$R$2&" | "&{P}D{n}&" | "&{P}C{n}&" | "&{P}F{n}'
                         f'&IF({P}E{n}="{FORMALIZACAO}",""," | "&{P}E{n})'
                         f'&" | "&{P}G{n}&" - "&{P}H{n}&"X"')
        wr.append(row)
    datas(wr, [2], total + 1)

    # ENTIDADE (bloco FLAT e, se houver diferido, bloco PARCELADA - cada um com todas as linhas)
    we = aba("Entidade", CAB_ENTIDADE)
    for tipo in (["FLAT", "PARCELADA"] if incluir_parcelada else ["FLAT"]):
        col = "I" if tipo == "FLAT" else "J"
        for i in range(total):
            n = 6 + i
            we.append([0, sob(n, f"Regras!$U{2 + i}"), sob(n, f"{P}$I$3"), sob(n, f'"{tipo}"'),
                       sob(n, base_f(n)), sob(n, fator_txt(col, n))])
    datas(we, [3], we.max_row)

    # TABELA (bloco FLAT)
    wt = aba("Tabela", CAB_TABELA)
    letras = [get_column_letter(c) for c in range(18, 23)]
    for i in range(total):
        n = 6 + i
        vals = [sob(n, f'IF(ROUND({P}{L}{n},2)=0,"0",SUBSTITUTE(ROUND({P}{L}{n},2)&"",",","."))')
                for L in letras]
        wt.append([0, sob(n, f"Regras!$U{2 + i}"), sob(n, f"{P}$I$3"), sob(n, '"FLAT"'),
                   sob(n, base_f(n)), 0, 0] + vals + [0] * 8)
    datas(wt, [3], wt.max_row)

    wb.active = 0
    wb.calculation.fullCalcOnLoad = True      # o Excel recalcula as fórmulas ao abrir
    wb.save(caminho)


def processar(caminho, convenio, vigencia, pasta, origem=None):
    origem = origem or ler_origem(caminho)
    registros, avisos = montar_registros(origem, convenio)
    problemas = validar(registros, origem, avisos)
    regras, entidade, tabela, incluir_parcelada = gerar_abas(registros, convenio, vigencia)

    arquivos = destinos(pasta, convenio, vigencia)
    os.makedirs(pasta, exist_ok=True)
    gravar(arquivos["REGRAS"], "Regras", CAB_REGRAS, regras)
    gravar(arquivos["ENTIDADE"], "Entidade", CAB_ENTIDADE, entidade)
    gravar(arquivos["TABELA"], "Tabela", CAB_TABELA, tabela)
    gerar_precificacao(arquivos["PRECIFICAÇÃO"], registros, convenio, vigencia, incluir_parcelada, regras)

    por_op = {}
    for r in registros:
        if not r.get("erro"):
            por_op[r["operacao"]] = por_op.get(r["operacao"], 0) + 1
    return dict(erros=sum(1 for r in registros if r.get("erro")), arquivos=arquivos,
                linhas_origem=len(origem["linhas"]), regras=len(regras),
                entidade=len(entidade), tabela=len(tabela), por_op=por_op,
                parcelada=incluir_parcelada, problemas=problemas)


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
# CONVÊNIOS DO SISTEMA (convenios.json)
# ----------------------------------------------------------------------
def carregar_convenios():
    pastas = [os.path.dirname(os.path.abspath(__file__)), os.getcwd()]
    if getattr(sys, "frozen", False):                 # rodando como .exe (PyInstaller)
        pastas.insert(0, os.path.dirname(os.path.abspath(sys.executable)))
        if getattr(sys, "_MEIPASS", None):
            pastas.append(sys._MEIPASS)
    for pasta in pastas:
        arq = os.path.join(pasta, "convenios.json")
        if os.path.exists(arq):
            try:
                with open(arq, encoding="utf-8") as f:
                    return [c["sigla"] for c in json.load(f) if c.get("sigla")]
            except Exception:  # noqa
                return []
    return []


def palpite_convenio(caminho, siglas):
    """Sugere o convênio pelo nome do arquivo (o usuário sempre confirma)."""
    stem = re.sub(r"[^A-Z0-9_]", "_", norm(os.path.splitext(os.path.basename(caminho))[0]).replace(" ", "_"))
    melhor = ""
    for s in siglas:
        k = re.sub(r"[^A-Z0-9_]", "_", norm(s).replace(" ", "_"))
        if len(k) >= 4 and k in stem and len(k) > len(melhor):
            melhor = s
    if melhor:
        return melhor
    for tok in re.split(r"_+", stem):
        if len(tok) >= 5 and tok not in ("DAYCOVAL", "DIVULGACAO", "TABELAS"):
            for s in siglas:
                if norm(s).startswith(tok):
                    return s
    return ""


# ----------------------------------------------------------------------
# JANELAS (tkinter)
# ----------------------------------------------------------------------
def janela_nomeamento(raiz, caminho, origem, siglas):
    """Caixa para escolher convênio, data e pasta; mostra o nome dos arquivos."""
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    resultado = {}

    jan = tk.Toplevel(raiz)
    jan.title("DAYCOVAL - Nomear arquivos")
    jan.resizable(False, False)
    frm = ttk.Frame(jan, padding=14)
    frm.grid(sticky="nsew")

    ttk.Label(frm, text=f"Planilha: {os.path.basename(caminho)}", wraplength=480,
              font=("Segoe UI", 9, "bold")).grid(row=0, column=0, columnspan=3, sticky="w")

    ttk.Label(frm, text="Convênio:").grid(row=1, column=0, sticky="w", pady=(12, 2))
    var_conv = tk.StringVar(value=palpite_convenio(caminho, siglas))
    cbo = ttk.Combobox(frm, textvariable=var_conv, values=siglas[:300], width=32)
    cbo.grid(row=1, column=1, sticky="w", pady=(12, 2))

    def filtrar(_evento=None):
        termo = var_conv.get().strip().upper()
        cbo["values"] = [s for s in siglas if termo in s.upper()][:300] if termo else siglas[:300]

    cbo.bind("<KeyRelease>", filtrar)
    ttk.Label(frm, text=("digite para buscar na lista de convênios" if siglas
                         else "convenios.json não encontrado: digite a sigla exata"),
              foreground="#666666" if siglas else "#B00020"
              ).grid(row=1, column=2, sticky="w", padx=8, pady=(12, 2))

    ttk.Label(frm, text="Data (vigência):").grid(row=2, column=0, sticky="w", pady=2)
    hoje = dt.date.today()
    var_data = tk.StringVar(value=f"{hoje:%d/%m/%Y}")
    ttk.Entry(frm, textvariable=var_data, width=14).grid(row=2, column=1, sticky="w", pady=2)
    ttk.Label(frm, text="dd/mm/aaaa", foreground="#666666").grid(row=2, column=2, sticky="w", padx=8)

    ttk.Label(frm, text="Pasta de saída:").grid(row=3, column=0, sticky="w", pady=2)
    var_pasta = tk.StringVar(value=os.path.dirname(os.path.abspath(caminho)))
    ttk.Entry(frm, textvariable=var_pasta, width=48).grid(row=3, column=1, columnspan=2, sticky="w", pady=2)

    def escolher_pasta():
        p = filedialog.askdirectory(parent=jan, initialdir=var_pasta.get())
        if p:
            var_pasta.set(p)

    ttk.Button(frm, text="Escolher...", command=escolher_pasta).grid(row=3, column=3, padx=4)

    ttk.Label(frm, foreground="#666666",
              text=f"{len(origem['linhas'])} linhas de tabelas lidas da planilha."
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
            messagebox.showwarning("DAYCOVAL", "Informe o convênio.", parent=jan)
            return
        if d is None:
            messagebox.showwarning("DAYCOVAL", "Data inválida. Use dd/mm/aaaa.", parent=jan)
            return
        if siglas and conv not in siglas and not messagebox.askyesno(
                "DAYCOVAL", f"'{conv}' não está na lista de convênios do sistema.\n\nUsar mesmo assim?",
                parent=jan):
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
            parent=raiz, title="Selecione a planilha de tabelas do banco DAYCOVAL",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")])
        if not caminho:
            return
        try:
            origem = ler_origem(caminho)
        except Exception as e:  # noqa
            messagebox.showerror("DAYCOVAL", f"Não foi possível ler a planilha:\n\n{e}")
            return
        dados = janela_nomeamento(raiz, caminho, origem, carregar_convenios())
        if not dados:
            return
        existentes = [os.path.basename(p) for p in
                      destinos(dados["pasta"], dados["convenio"], dados["vigencia"]).values()
                      if os.path.exists(p)]
        if existentes and not messagebox.askyesno(
                "DAYCOVAL", "Estes arquivos já existem e serão substituídos:\n\n"
                            + "\n".join(existentes) + "\n\nContinuar?"):
            return
        try:
            res = processar(caminho, dados["convenio"], dados["vigencia"], dados["pasta"], origem)
        except PermissionError:
            messagebox.showerror("DAYCOVAL", "Não foi possível salvar. Feche os arquivos de saída "
                                             "no Excel e tente novamente.")
            return
        except Exception as e:  # noqa
            messagebox.showerror("DAYCOVAL", f"Erro na conversão:\n\n{e}")
            return
        (messagebox.showwarning if res["problemas"] else messagebox.showinfo)(
            "DAYCOVAL - Conversão concluída", texto_resumo(res))
    finally:
        raiz.destroy()


# ----------------------------------------------------------------------
# EXECUÇÃO
# ----------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Converte tabelas DAYCOVAL em REGRAS/ENTIDADE/TABELA/PRECIFICAÇÃO.")
    ap.add_argument("arquivo", nargs="?", help="planilha do banco (.xlsx). Sem argumento: abre as janelas.")
    ap.add_argument("--convenio", help="sigla do convênio no sistema (ex.: GOV_RJ)")
    ap.add_argument("--vigencia", help="dd/mm/aaaa (padrão: hoje)")
    ap.add_argument("--pasta", help="pasta de saída (padrão: a da planilha)")
    args = ap.parse_args()

    if not args.arquivo:
        try:
            import tkinter  # noqa: F401
        except ImportError:
            print("tkinter não está disponível. Use:  python converter_daycoval.py arquivo.xlsx "
                  "--convenio GOV_RJ --vigencia dd/mm/aaaa")
            sys.exit(1)
        executar_janelas()
        return

    origem = ler_origem(args.arquivo)
    convenio = args.convenio or palpite_convenio(args.arquivo, carregar_convenios())
    if not convenio:
        print("Informe o convênio com --convenio (ex.: --convenio GOV_RJ).")
        sys.exit(1)
    if args.vigencia:
        vigencia = dt.datetime.strptime(args.vigencia, "%d/%m/%Y")
    else:
        h = dt.date.today()
        vigencia = dt.datetime(h.year, h.month, h.day)
    pasta = args.pasta or os.path.dirname(os.path.abspath(args.arquivo))
    print(texto_resumo(processar(args.arquivo, convenio, vigencia, pasta, origem)))


if __name__ == "__main__":
    try:
        main()
    except ModuleNotFoundError as ex:
        msg = (f"Falta instalar um módulo: {ex.name}\n\nAbra o Prompt de Comando uma única vez "
               "e digite:\npip install openpyxl")
        try:
            import tkinter as tk
            from tkinter import messagebox
            r = tk.Tk(); r.withdraw()
            messagebox.showerror("DAYCOVAL", msg)
        except Exception:  # noqa
            print(msg)
