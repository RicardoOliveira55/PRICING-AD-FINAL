"""Cálculo da precificação (AD TOP ... AD ZERO) no próprio sistema.

Reproduz, em Python, as fórmulas da planilha PRECIFICAÇÃO gerada pelos conversores:

    VP  = FLAT + ANTECIPAÇÃO + BONUS + SEGURO          (coluna VP(<10%))
    VF  = VP - VP * 4,5%                               (coluna VF-5% (>10%))
    AD  = ROUND( escada(VF) / 0,05 ) * 0,05            (5 faixas)

A "escada" usa os degraus e as faixas (FAIXAS_AD / DEGRAUS_AD) do conversor do banco.
"""

import io
from decimal import ROUND_HALF_UP, Decimal

import openpyxl
import pandas as pd

NOMES_AD = ["AD TOP", "AD PRIME", "SUB AD", "DIAMANTE", "AD ZERO"]
PASSO = Decimal("0.05")
DESCONTO_PADRAO = Decimal("0.045")


def _d(v):
    if v is None or v == "":
        return Decimal("0")
    if isinstance(v, Decimal):
        return v
    try:
        return Decimal(str(v).replace(",", "."))
    except Exception:  # noqa
        return Decimal("0")


def _arredonda(x):
    """ROUND(x/0,05;0)*0,05 do Excel (meio sempre para cima)."""
    return (x / PASSO).quantize(Decimal(1), rounding=ROUND_HALF_UP) * PASSO


def _fmt(d):
    return format(d.normalize(), "f").replace(".", ",")


def calcular(mod, flat, antecipacao=0, bonus=0, seguro=0, desconto=None):
    """Devolve VP, desconto, VF e as 5 faixas AD, com a regra aplicada em cada uma."""
    desconto = DESCONTO_PADRAO if desconto is None else _d(desconto)
    vp = _d(flat) + _d(antecipacao) + _d(bonus) + _d(seguro)
    desc = vp * desconto
    vf = vp - desc

    ad = []
    for nome, (limite, fixo, deducao) in zip(NOMES_AD, mod.FAIXAS_AD):
        regra, bruto = None, None
        for corte, valor in mod.DEGRAUS_AD:
            if vf < corte:
                bruto, regra = valor, f"degrau (VF < {_fmt(corte)})"
                break
        if bruto is None:
            if vf < limite:
                bruto, regra = fixo, f"piso {_fmt(fixo)}"
            else:
                bruto, regra = vf - deducao, f"VF − {_fmt(deducao)}"
        ad.append({"nome": nome, "valor": _arredonda(bruto), "regra": regra})
    return {"vp": vp, "desconto": desc, "vf": vf, "ad": ad}


def _f(d, casas=2):
    return float(d.quantize(Decimal(1).scaleb(-casas), rounding=ROUND_HALF_UP))


def grade(mod, de, ate, passo, antecipacao=0, bonus=0, seguro=0, desconto=None, limite=600):
    """Tabela com várias linhas de FLAT (de..até, a cada 'passo')."""
    de, ate, passo = _d(de), _d(ate), _d(passo)
    if passo <= 0 or ate < de:
        raise ValueError("Confira os valores: 'até' precisa ser maior que 'de' e o passo maior que zero.")
    linhas, v = [], de
    while v <= ate and len(linhas) < limite:
        r = calcular(mod, v, antecipacao, bonus, seguro, desconto)
        linha = {"FLAT": _f(v), "VP": _f(r["vp"]), "VF": _f(r["vf"], 4)}
        linha.update({a["nome"]: _f(a["valor"]) for a in r["ad"]})
        linhas.append(linha)
        v += passo
    return pd.DataFrame(linhas)


def _cabecalho(ws):
    """Acha a linha de cabeçalho (FLAT + PRODUTO) nas primeiras linhas da aba."""
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=20, values_only=True), start=1):
        nomes = [str(c).strip().upper() if c is not None else "" for c in row]
        if "FLAT" in nomes and "PRODUTO" in nomes:
            return i, nomes
    return None, None


def recalcular_planilha(mod, conteudo, desconto=None):
    """Lê uma planilha PRECIFICAÇÃO (.xlsx) e recalcula as faixas AD de cada linha.

    Usa só as colunas de entrada (FLAT, ANTECIPAÇÃO, BONUS, SEGURO e, se existir, o bloco
    FLAT2/BONUS), por isso funciona mesmo que o arquivo não tenha os resultados das fórmulas.
    Devolve (DataFrame, avisos).
    """
    wb = openpyxl.load_workbook(io.BytesIO(conteudo), data_only=True)
    ws = wb["Precificação"] if "Precificação" in wb.sheetnames else wb.worksheets[0]
    linha_cab, nomes = _cabecalho(ws)
    if not linha_cab:
        raise ValueError("Não encontrei o cabeçalho da precificação (colunas PRODUTO e FLAT).")

    def col(nome, ocorrencia=1):
        achados = [j for j, n in enumerate(nomes) if n == nome]
        return achados[ocorrencia - 1] if len(achados) >= ocorrencia else None

    c = {k: col(k) for k in ("ID", "PRODUTO", "OPERAÇÃO", "CÓDIGO + TAXA", "PRAZO DE", "PRAZO ATÉ",
                             "FLAT", "ANTECIPAÇÃO", "BONUS", "SEGURO")}
    c_flat2, c_bonus2 = col("FLAT2"), col("BONUS", 2)
    avisos, saida = [], []

    for numero, row in enumerate(ws.iter_rows(min_row=linha_cab + 1, values_only=True), start=linha_cab + 1):
        get = lambda k: row[c[k]] if c.get(k) is not None and c[k] < len(row) else None  # noqa: E731
        produto, flat = get("PRODUTO"), get("FLAT")
        if produto in (None, "") and flat in (None, ""):
            continue
        if produto in (0, "0") or flat in (None, ""):
            avisos.append(f"Linha {numero}: sem produto/FLAT, ignorada.")
            continue
        r = calcular(mod, flat, get("ANTECIPAÇÃO"), get("BONUS"), get("SEGURO"), desconto)
        item = {
            "PRODUTO": produto, "OPERAÇÃO": get("OPERAÇÃO"), "CÓDIGO + TAXA": get("CÓDIGO + TAXA"),
            "PRAZO DE": get("PRAZO DE"), "PRAZO ATÉ": get("PRAZO ATÉ"),
            "FLAT": _f(_d(flat)), "ANTECIPAÇÃO": _f(_d(get("ANTECIPAÇÃO"))),
            "BONUS": _f(_d(get("BONUS"))), "SEGURO": _f(_d(get("SEGURO"))),
            "VP": _f(r["vp"]), "VF": _f(r["vf"], 4),
        }
        item.update({a["nome"]: _f(a["valor"]) for a in r["ad"]})
        # bloco FLAT2 (Digio: Portabilidade / Refin da Portabilidade)
        if c_flat2 is not None:
            f2 = row[c_flat2] if c_flat2 < len(row) else None
            if f2 not in (None, ""):
                b2 = row[c_bonus2] if c_bonus2 is not None and c_bonus2 < len(row) else None
                r2 = calcular(mod, f2, 0, b2, 0, desconto)
                item["FLAT2"] = _f(_d(f2))
                item["BONUS (FLAT2)"] = _f(_d(b2))
                item.update({f"{a['nome']} (FLAT2)": _f(a["valor"]) for a in r2["ad"]})
        saida.append(item)

    if not saida:
        raise ValueError("A planilha não tem linhas com FLAT preenchido.")
    return pd.DataFrame(saida), avisos


def para_excel(df, aba="Precificação AD"):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.to_excel(w, sheet_name=aba, index=False)
        ws = w.book.active
        ws.freeze_panes = "A2"
        for coluna in ws.columns:
            tam = max(len(str(c.value)) if c.value is not None else 0 for c in coluna)
            ws.column_dimensions[coluna[0].column_letter].width = min(max(tam + 2, 8), 48)
    return buf.getvalue()
