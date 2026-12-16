import datetime as dt
import hashlib
import html
import io

import pandas as pd
import streamlit as st

import armazenamento
import execucoes as ex
import precificacao as pc
import tema
from painel_css import CSS_PAINEL

_e = html.escape
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

PAGINAS = ["Início", "Precificação", "Extração", "Acompanhamento", "Relatórios"]
STATUS = {
    "executando": ("Executando", "run"),
    "concluida": ("Concluída", "ok"),
    "alertas": ("Com alertas", "warn"),
    "erro": ("Erro", "err"),
}
CINZAS = ["#E6E6E6", "#a1a1aa", "#71717a", "#52525b", "#3f3f46", "#27272a"]
DIAS = ["segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado", "domingo"]
MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro",
         "outubro", "novembro", "dezembro"]

ICONE = ('<svg viewBox="0 0 24 24" fill="none" stroke="#52525b" stroke-width="1.5" stroke-linecap="round" '
         'stroke-linejoin="round"><path d="M12 16V4m0 0L7 9m5-5 5 5"/>'
         '<path d="M4 16v3a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-3"/></svg>')


# ----------------------------------------------------------------------
# Auxiliares
# ----------------------------------------------------------------------
def _seguro(fn, *args, **kw):
    """Chama o widget com os parâmetros novos e recua se a versão do Streamlit não os tiver."""
    for retirar in ((), ("width",), ("width", "icon")):
        try:
            return fn(*args, **{k: v for k, v in kw.items() if k not in retirar})
        except TypeError:
            continue
    return fn(*args)


def _card():
    return st.container(border=True)


def _dt(iso):
    return dt.datetime.fromisoformat(iso) if iso else None


def _fmt_dh(iso):
    d = _dt(iso)
    return d.strftime("%d/%m/%Y %H:%M") if d else "-"


def _fmt_hm(iso):
    d = _dt(iso)
    return d.strftime("%d/%m %H:%M") if d else "-"


def _fmt_data(iso):
    return dt.date.fromisoformat(iso).strftime("%d/%m/%Y") if iso else "-"


def _fmt_dur(s):
    if s is None:
        return "-"
    return f"{s:.1f}s" if s < 60 else f"{int(s // 60)}min {int(s % 60)}s"


def _fmt_tam(b):
    if not b:
        return "-"
    return f"{b / 1024:.0f} KB" if b < 1024 * 1024 else f"{b / 1024 / 1024:.1f} MB"


def _n(v):
    try:
        return f"{int(v):,}".replace(",", ".")
    except Exception:  # noqa
        return str(v)


def _pct(d, casas=2):
    return f"{float(d):.{casas}f}".replace(".", ",")


def _n_prob(meta):
    r = meta.get("resumo") or {}
    return r.get("n_problemas", len(r.get("problemas") or []))


def _ir(pagina):
    st.session_state.pagina = pagina


def _titulo(kicker, titulo, sub):
    st.markdown(f'<div><div class="pg-kicker">{_e(kicker)}</div><div class="pg-title">{_e(titulo)}</div>'
                f'<div class="pg-sub">{_e(sub)}</div></div>', unsafe_allow_html=True)


def _sec(texto):
    st.markdown(f'<div class="sec">{_e(texto)}</div>', unsafe_allow_html=True)


def _kpis(itens, colunas=4, destaque=None):
    """itens: [(rótulo, valor, subtítulo)]; destaque = índice do cartão em evidência."""
    cel = []
    for i, (rot, val, sub) in enumerate(itens):
        cel.append(
            f'<div class="kpi{" hi" if i == destaque else ""}"><div class="kpi-h">'
            f'<span class="kl">{_e(str(rot))}</span><span class="kpi-i">{i + 1:02d}</span></div>'
            f'<div class="kv">{_e(str(val))}</div><div class="ks">{_e(str(sub))}</div></div>')
    st.markdown(f'<div class="kpis" style="--n:{colunas}">{"".join(cel)}</div>', unsafe_allow_html=True)


def _ranking(itens, vazio="Sem dados no período."):
    """itens: [(nome, valor, subtítulo)] já ordenados (maior primeiro)."""
    if not itens:
        st.markdown(f'<div class="msg info">{_e(vazio)}</div>', unsafe_allow_html=True)
        return
    maior = max(v for _, v, _ in itens) or 1
    linhas = []
    for i, (nome, val, sub) in enumerate(itens):
        linhas.append(
            f'<div class="rk-it{" top" if i == 0 else ""}"><div class="rk-row">'
            f'<span class="rk-n">{i + 1:02d}</span><span class="rk-name" title="{_e(str(nome))}">{_e(str(nome))}</span>'
            f'<span class="rk-v">{_n(val)}</span>'
            f'<div class="rk-bar"><i style="width:{val / maior * 100:.1f}%"></i></div>'
            f'{f"<div class=rk-s>{_e(sub)}</div>" if sub else ""}</div></div>')
    st.markdown(f'<div class="rk">{"".join(linhas)}</div>', unsafe_allow_html=True)


def _barra_ops(dados):
    total = sum(dados.values()) or 1
    segs, leg = [], []
    for i, (nome, n) in enumerate(dados.items()):
        cor = CINZAS[i % len(CINZAS)]
        segs.append(f'<span style="width:{n / total * 100:.2f}%;background:{cor}"></span>')
        leg.append(f'<span><i style="background:{cor}"></i>{_e(str(nome).title())} <b>{_n(n)}</b></span>')
    st.markdown(f'<div class="ops-bar">{"".join(segs)}</div><div class="ops-leg">{"".join(leg)}</div>',
                unsafe_allow_html=True)


def _vazio(titulo, texto):
    st.markdown(f'<div class="vazio">{ICONE}<b>{_e(titulo)}</b>{_e(texto)}</div>', unsafe_allow_html=True)


def _etapas(meta):
    """Etapas do processo conforme o status."""
    nomes = ["Upload", "Processamento", "Arquivos", "Validação"]
    s = meta["status"]
    if s == "concluida":
        est = ["ok", "ok", "ok", "ok"]
    elif s == "alertas":
        est = ["ok", "ok", "ok", "warn"]
    elif s == "erro":
        est = ["ok", "err", "", ""]
    else:
        est = ["ok", "run", "", ""]
    st.markdown('<div class="stp">' + "".join(
        f'<div class="stp-i {c}"><b></b>{n}</div>' for n, c in zip(nomes, est)) + "</div>",
        unsafe_allow_html=True)


def _tabela_html(linhas, cab):
    """cab: [(título, numérico?)]; linhas: lista de tuplas."""
    th = "".join(f'<th class="{"n" if n else ""}">{_e(t)}</th>' for t, n in cab)
    tr = "".join("<tr>" + "".join(
        f'<td class="{"n" if cab[j][1] else ""}">{_e(str(c))}</td>' for j, c in enumerate(l)) + "</tr>"
        for l in linhas)
    st.markdown(f'<table class="tbl"><tr>{th}</tr>{tr}</table>', unsafe_allow_html=True)


@st.cache_data(show_spinner=False)
def _analisar(chave, nome, conteudo):
    return ex.analisar_planilha(chave, nome, conteudo)


# ----------------------------------------------------------------------
# Painel de resultado de uma execução
# ----------------------------------------------------------------------
def _painel(meta, ctx):
    rot, cls = STATUS.get(meta["status"], (meta["status"], ""))
    st.markdown(
        f'<div class="res-top"><span class="pill {cls}">{rot.upper()}</span>'
        f'<span class="res-m"><b>{_e(meta["script"])}</b> · {_e(meta["convenio"])} · '
        f'vigência {_fmt_data(meta["vigencia"])}</span>'
        f'<span class="res-m2">{_fmt_dh(meta["inicio"])} · {_fmt_dur(meta.get("duracao_s"))}</span></div>'
        f'<div class="res-f">{_e(meta["arquivo_origem"])}</div>', unsafe_allow_html=True)
    _etapas(meta)

    if meta["status"] == "executando":
        st.markdown('<div class="run-bar"></div>', unsafe_allow_html=True)
        return
    if meta["status"] == "erro":
        st.markdown(f'<div class="msg err">{_e(meta.get("erro", "Erro desconhecido."))}</div>', unsafe_allow_html=True)
        if meta.get("traceback"):
            with st.popover("Detalhes técnicos"):
                st.code(meta["traceback"])
        return

    r = meta.get("resumo") or {}
    _kpis([("Linhas na origem", _n(r.get("linhas_origem", 0)), ""), ("Regras", _n(r.get("regras", 0)), ""),
           ("Entidade", _n(r.get("entidade", 0)), ""), ("Tabela", _n(r.get("tabela", 0)), "")])
    if r.get("por_op"):
        _barra_ops(r["por_op"])

    n = _n_prob(meta)
    if n:
        with st.popover(f"⚠ {n} ponto(s) para verificar"):
            if r.get("erros"):
                st.markdown(f'<div class="msg err">{r["erros"]} linha(s) com erro foram gravadas com 0 em todos '
                            'os campos. Corrija ou remova antes de importar.</div>', unsafe_allow_html=True)
            for p in (r.get("problemas") or [])[:30]:
                st.markdown(f"- {p}")
            if n > len(r.get("problemas") or []):
                st.caption(f"... e mais {n - len(r.get('problemas') or [])}")
    else:
        st.markdown('<span class="pill ok">VALIDAÇÕES OK · SEM PENDÊNCIAS</span>', unsafe_allow_html=True)

    disp = ex.arquivos_disponiveis(meta)
    if disp:
        cols = st.columns(len(disp))
        for col, (tipo, nome) in zip(cols, disp.items()):
            dados = ex.ler_arquivo(meta["usuario"], meta["id"], nome)
            with col:
                _seguro(st.download_button, tipo, dados, file_name=nome, mime=XLSX,
                        key=f"dl_{ctx}_{meta['id']}_{tipo}", icon=":material/download:", width="stretch")
                st.markdown(f'<div class="fn" title="{_e(nome)}">{_e(nome)}</div>', unsafe_allow_html=True)
        z1, z2 = st.columns(2)
        with z1:
            _seguro(st.download_button, "Baixar todos (.zip)", ex.zip_bytes(meta["usuario"], meta["id"]),
                    file_name=f"{meta['script']}_{meta['convenio']}_{meta['id']}.zip".replace(" ", "_"),
                    mime="application/zip", key=f"zip_{ctx}_{meta['id']}", icon=":material/folder_zip:", width="stretch")
        with z2:
            orig = ex.ler_origem_bytes(meta["usuario"], meta["id"])
            if orig:
                _seguro(st.download_button, "Planilha original", orig, file_name=meta["arquivo_origem"],
                        key=f"orig_{ctx}_{meta['id']}", icon=":material/description:", width="stretch")
    elif meta.get("arquivos"):
        st.markdown('<div class="msg info">Os arquivos desta execução expiraram no servidor. '
                    'Os dados continuam no histórico e nos relatórios.</div>', unsafe_allow_html=True)


# ----------------------------------------------------------------------
# Página: Início
# ----------------------------------------------------------------------
def pagina_inicio(usuario):
    regs, aviso = ex.historico()
    fin = [m for m in regs if m["status"] != "executando"]
    agora = tema.agora_brt()
    saud = "Bom dia" if agora.hour < 12 else ("Boa tarde" if agora.hour < 18 else "Boa noite")
    _titulo("01 / Início", f"{saud}, {usuario}",
            f"{DIAS[agora.weekday()].capitalize()}, {agora.day} de {MESES[agora.month - 1]} de {agora.year}"
            " · visão geral da operação")

    total = len(fin)
    arq = sum(len(m.get("arquivos") or {}) for m in fin)
    linhas = sum((m.get("resumo") or {}).get("linhas_origem", 0) for m in fin)
    ok = sum(1 for m in fin if m["status"] in ("concluida", "alertas"))
    _kpis([
        ("Planilhas importadas", _n(total), "acumulado"),
        ("Arquivos gerados", _n(arq), "regras · entidade · tabela · precificação"),
        ("Linhas processadas", _n(linhas), "somadas das planilhas dos bancos"),
        ("Taxa de sucesso", f"{ok / total * 100:.0f}%" if total else "—", "execuções sem erro"),
    ], destaque=1)

    esq, dir_ = st.columns([7, 5], gap="medium")
    with esq:
        _sec("Acesso rápido")
        itens = [
            ("Extração", "Converta as planilhas dos bancos em REGRAS, ENTIDADE, TABELA e PRECIFICAÇÃO.",
             list(ex.SCRIPTS), "Extração"),
            ("Precificação", "Simule o percentual de AD TOP a AD ZERO a partir de FLAT, bônus e seguro.",
             ["Simulador", "Grade", "Lote"], "Precificação"),
            ("Acompanhamento", "Etapas de cada processo, alertas de validação e downloads.",
             ["Etapas", "Alertas"], "Acompanhamento"),
            ("Relatórios", "Ranking de arquivos gerados e exportação do histórico acumulado.",
             ["Ranking", "Excel"], "Relatórios"),
        ]
        for linha in (itens[:2], itens[2:]):
            cols = st.columns(2, gap="small")
            for col, (nome, desc, tags, destino) in zip(cols, linha):
                with col:
                    with _card():
                        idx = [i[3] for i in itens].index(destino) + 1
                        st.markdown(
                            f'<div class="kpi-h"><span class="kl">{nome}</span><span class="kpi-i">{idx:02d}</span></div>'
                            f'<div style="font-size:.8rem;color:#a1a1aa;margin:.6rem 0 .7rem;min-height:2.9em">{_e(desc)}</div>'
                            f'<div class="chips">{"".join(f"<span class=pill>{_e(t)}</span>" for t in tags)}</div>',
                            unsafe_allow_html=True)
                        _seguro(st.button, "Abrir  →", key=f"ir_{destino}", on_click=_ir, args=(destino,),
                                width="stretch")
    with dir_:
        _sec("Atividade recente")
        with _card():
            if not fin:
                _vazio("Nenhuma atividade ainda", "As execuções aparecem aqui.")
            else:
                itens = []
                for m in fin[:7]:
                    cls = STATUS.get(m["status"], ("", ""))[1]
                    r = m.get("resumo") or {}
                    sub = f'{_n(r.get("linhas_origem", 0))} linhas · {len(m.get("arquivos") or {})} arquivos'
                    itens.append(
                        f'<div class="fd-i {cls}"><i></i><div><div class="fd-t">{_e(m["script"])} · {_e(m["convenio"])}</div>'
                        f'<div class="fd-s">{_e(sub)} · {_e(m["usuario"])}</div></div>'
                        f'<div class="fd-r">{_fmt_hm(m["inicio"])}</div></div>')
                st.markdown("".join(itens), unsafe_allow_html=True)
    if aviso:
        st.markdown(f'<div class="msg warn">Histórico permanente indisponível: {_e(aviso)}</div>', unsafe_allow_html=True)


# ----------------------------------------------------------------------
# Página: Precificação
# ----------------------------------------------------------------------
def _entradas_calculo(prefixo, mostrar_flat=True):
    """Campos comuns (FLAT, antecipação, bônus, seguro, desconto). Devolve dict."""
    c1, c2 = st.columns(2)
    kw = dict(min_value=0.0, step=0.05, format="%.2f")
    v = {}
    if mostrar_flat:
        v["flat"] = c1.number_input("FLAT", value=2.00, key=f"{prefixo}_flat", **kw)
    v["antecipacao"] = c2.number_input("Antecipação", value=0.0, key=f"{prefixo}_ant", **kw)
    v["bonus"] = c1.number_input("Bônus", value=0.0, key=f"{prefixo}_bonus", **kw)
    v["seguro"] = c2.number_input("Seguro", value=0.0, key=f"{prefixo}_seg", **kw)
    return v


def _simulador():
    esq, dir_ = st.columns([4, 8], gap="medium")
    with esq:
        with _card():
            _sec("Entradas")
            banco = st.selectbox("Faixas do banco", list(ex.SCRIPTS), key="sim_banco")
            v = _entradas_calculo("sim")
            with st.expander("Parâmetros avançados"):
                desc = st.number_input("Desconto sobre o VP (%)", min_value=0.0, max_value=50.0, value=4.5,
                                       step=0.1, format="%.2f", key="sim_desc")
    r = pc.calcular(ex.carregar(banco), v["flat"], v["antecipacao"], v["bonus"], v["seguro"], desc / 100)
    with dir_:
        with _card():
            _sec("Cálculo")
            st.markdown(
                f'<div class="calc">VP <b>{_pct(r["vp"])}</b><span class="op">−</span>{_pct(desc, 1)}% '
                f'<b>{_pct(r["desconto"], 4)}</b><span class="op">=</span>VF <b>{_pct(r["vf"], 4)}</b></div>'
                '<div class="ks" style="margin-top:.5rem">VP = FLAT + antecipação + bônus + seguro · '
                'as faixas AD usam o VF.</div>', unsafe_allow_html=True)
            _sec("Resultado por tabela")
            cel = []
            for i, a in enumerate(r["ad"]):
                cel.append(
                    f'<div class="adc{" hi" if i == 0 else ""}"><div class="kpi-h"><span class="kl">{a["nome"]}</span>'
                    f'<span class="kpi-i">{i + 1:02d}</span></div>'
                    f'<div class="adv">{_pct(a["valor"])}<small>%</small></div>'
                    f'<div class="adr">{_e(a["regra"])}</div></div>')
            st.markdown(f'<div class="adg">{"".join(cel)}</div>', unsafe_allow_html=True)


def _grade():
    with _card():
        _sec("Parâmetros da grade")
        banco = st.selectbox("Faixas do banco", list(ex.SCRIPTS), key="grd_banco")
        c1, c2, c3 = st.columns(3)
        de = c1.number_input("FLAT de", min_value=0.0, value=0.50, step=0.05, format="%.2f", key="grd_de")
        ate = c2.number_input("FLAT até", min_value=0.0, value=3.00, step=0.05, format="%.2f", key="grd_ate")
        passo = c3.number_input("Passo", min_value=0.01, value=0.05, step=0.01, format="%.2f", key="grd_passo")
        v = _entradas_calculo("grd", mostrar_flat=False)
    try:
        df = pc.grade(ex.carregar(banco), de, ate, passo, v["antecipacao"], v["bonus"], v["seguro"])
    except ValueError as e:
        st.markdown(f'<div class="msg err">{_e(str(e))}</div>', unsafe_allow_html=True)
        return
    st.markdown(f'<div class="ks">{_n(len(df))} linhas · VP = FLAT + antecipação + bônus + seguro</div>',
                unsafe_allow_html=True)
    st.dataframe(df, hide_index=True, height=330)
    b1, b2, _ = st.columns([1.4, 1.4, 3])
    with b1:
        _seguro(st.download_button, "Baixar grade (.xlsx)", pc.para_excel(df, "Grade AD"),
                file_name="grade_precificacao_ad.xlsx", mime=XLSX, key="grd_xlsx",
                icon=":material/download:", width="stretch")
    with b2:
        _seguro(st.download_button, "Baixar grade (.csv)", df.to_csv(index=False, sep=";").encode("utf-8-sig"),
                file_name="grade_precificacao_ad.csv", mime="text/csv", key="grd_csv",
                icon=":material/table_view:", width="stretch")


def _lote():
    with _card():
        _sec("Recalcular uma planilha PRECIFICAÇÃO")
        c1, c2 = st.columns([3, 1])
        arq = c1.file_uploader("Planilha PRECIFICAÇÃO (.xlsx) gerada pela extração",
                               type=["xlsx", "xlsm"], key="lote_up")
        banco = c2.selectbox("Faixas do banco", list(ex.SCRIPTS), key="lote_banco")
    if arq is None:
        _vazio("Envie a planilha de precificação",
               "O sistema lê FLAT, antecipação, bônus e seguro de cada linha e calcula AD TOP a AD ZERO.")
        return
    try:
        df, avisos = pc.recalcular_planilha(ex.carregar(banco), arq.getvalue())
    except Exception as e:  # noqa
        st.markdown(f'<div class="msg err">Não foi possível ler a planilha: {_e(str(e))}</div>', unsafe_allow_html=True)
        return
    _kpis([("Linhas calculadas", _n(len(df)), arq.name), ("AD TOP médio", _pct(df["AD TOP"].mean()), "média das linhas"),
           ("AD ZERO médio", _pct(df["AD ZERO"].mean()), "média das linhas"),
           ("Avisos", _n(len(avisos)), "linhas ignoradas")])
    if avisos:
        with st.popover(f"⚠ {len(avisos)} aviso(s)"):
            for a in avisos[:30]:
                st.markdown(f"- {a}")
    st.dataframe(df, hide_index=True, height=300)
    _seguro(st.download_button, "Baixar resultado (.xlsx)", pc.para_excel(df), file_name="precificacao_recalculada.xlsx",
            mime=XLSX, key="lote_xlsx", icon=":material/download:")


def pagina_precificacao(usuario):
    _titulo("02 / Precificação", "Simulador de tabelas AD",
            "Calcule no sistema o percentual de AD TOP a AD ZERO, com as mesmas fórmulas da planilha de precificação")
    t1, t2, t3 = st.tabs(["Simulador", "Grade de referência", "Planilha em lote"])
    with t1:
        _simulador()
    with t2:
        _grade()
    with t3:
        _lote()


# ----------------------------------------------------------------------
# Página: Extração
# ----------------------------------------------------------------------
def _sobre_banco(banco, regs):
    cfg = ex.SCRIPTS[banco]
    do_banco = [m for m in regs if m["script"] == banco and m["status"] != "executando"]
    _sec(f"Sobre a extração · {banco}")
    st.markdown(f'<div style="font-size:.85rem;color:#d4d4d8">{_e(cfg["descricao"])}</div>'
                f'<div class="ks" style="margin-top:.3rem">{_e(cfg["entrada"])}</div>', unsafe_allow_html=True)
    _sec("Como o arquivo é lido")
    st.markdown("".join(f'<div class="fd-i"><i></i><div class="fd-t">{_e(t)}</div><div></div></div>'
                        for t in cfg["leitura"]), unsafe_allow_html=True)
    _sec("Saídas geradas")
    st.markdown('<div class="chips">' + "".join(f"<span class=pill>{t}</span>"
                for t in ("REGRAS", "ENTIDADE", "TABELA", "PRECIFICAÇÃO")) + "</div>", unsafe_allow_html=True)
    _sec("Histórico do banco")
    ult = do_banco[0]["inicio"] if do_banco else None
    _kpis([("Planilhas", _n(len(do_banco)), "importadas"),
           ("Arquivos", _n(sum(len(m.get("arquivos") or {}) for m in do_banco)), "gerados"),
           ("Última", _fmt_hm(ult) if ult else "—", "importação")], colunas=3)


def _detalhes_arquivo(info, banco):
    d = info["detalhes"]
    st.markdown(
        f'<div class="res-top"><span class="pill ok">ARQUIVO LIDO</span><span class="res-m"><b>{_e(info["nome"])}</b></span>'
        f'<span class="res-m2">{_fmt_tam(info["tamanho"])} · {banco}</span></div>', unsafe_allow_html=True)
    prazo = "—" if d.get("prazo_min") is None else f'{d["prazo_min"]:.0f} a {d["prazo_max"]:.0f}'
    rem = "—" if d.get("remun_min") is None else f'{_pct(d["remun_min"])} a {_pct(d["remun_max"])}'
    _kpis([("Linhas extraídas", _n(info["linhas"]), "da planilha do banco"),
           ("Tabelas", _n(d.get("tabelas", 0)), "códigos distintos"),
           ("Prazos", prazo, "meses (mín. a máx.)"),
           ("Remuneração à vista", rem, f'{_n(d.get("com_diferido", 0))} linhas com diferido')])
    c1, c2 = st.columns(2, gap="medium")
    with c1:
        _sec("Por operação")
        ops = list(d["por_operacao"].items())
        _tabela_html([(k, _n(v)) for k, v in ops[:8]], [("Operação", False), ("Linhas", True)])
    with c2:
        _sec("Por produto")
        prods = list(d["por_produto"].items())
        linhas = [(k, _n(v)) for k, v in prods[:7]]
        if len(prods) > 7:
            linhas.append((f"+ {len(prods) - 7} outros", _n(sum(v for _, v in prods[7:]))))
        _tabela_html(linhas, [("Produto", False), ("Linhas", True)])
    conv = info["convenios"]
    txt = f'Convênio sugerido: <b>{_e(", ".join(conv))}</b>' if conv else "Convênio não identificado no arquivo"
    if info["data_arquivo"]:
        txt += f' · Início no arquivo: <b>{info["data_arquivo"]:%d/%m/%Y}</b>'
    st.markdown(f'<div class="ks">{txt}</div>', unsafe_allow_html=True)
    if d.get("avisos"):
        with st.popover(f"⚠ {len(d['avisos'])} aviso(s) da leitura"):
            for a in d["avisos"][:25]:
                st.markdown(f"- {a}")


def pagina_extracao(usuario):
    _titulo("03 / Extração", "Extração de tabelas dos bancos",
            "Escolha o banco, envie a planilha e gere REGRAS, ENTIDADE, TABELA e PRECIFICAÇÃO")
    regs, _ = ex.historico()
    banco = st.radio("Banco", list(ex.SCRIPTS), horizontal=True, key="ext_banco", label_visibility="collapsed")
    if "uploader_key" not in st.session_state:
        st.session_state.uploader_key = 0
    st.session_state.setdefault("ext_vista", "Arquivo")

    col_e, col_r = st.columns([5, 7], gap="medium")
    with col_r:
        with _card():
            slot = st.empty()

    info = None
    with col_e:
        with _card():
            _sec("Entrada")
            arquivo = st.file_uploader("Planilha do banco (.xlsx)", type=["xlsx", "xlsm"],
                                       key=f"up_{banco}_{st.session_state.uploader_key}")
            convenio, vigencia = "", dt.date.today()
            if arquivo is not None:
                conteudo = arquivo.getvalue()
                sha = hashlib.md5(conteudo).hexdigest()[:10]
                try:
                    info = _analisar(banco, arquivo.name, conteudo)
                except Exception as e:  # noqa
                    st.markdown(f'<div class="msg err">Não foi possível ler a planilha: {_e(str(e))}</div>',
                                unsafe_allow_html=True)
                if info:
                    padrao = info["convenios"][0] if info["convenios"] else ""
                    c1, c2 = st.columns(2)
                    convenio = c1.text_input("Convênio", value=padrao, key=f"conv_{banco}_{sha}").strip()
                    vigencia = c2.date_input("Data (vigência)", value=dt.date.today(), format="DD/MM/YYYY",
                                             key=f"vig_{banco}_{sha}")
                    dica = f"{_n(info['linhas'])} linhas lidas"
                    if info["data_arquivo"]:
                        dica += f" · Início no arquivo do banco: {info['data_arquivo']:%d/%m/%Y}"
                    st.caption(dica)
                    if info["conhecidos"]:
                        st.caption("Convênios conhecidos: " + " · ".join(info["conhecidos"]))
                    if len(info["convenios"]) > 1:
                        st.caption(f"⚠ A planilha tem {len(info['convenios'])} empregadores "
                                   f"({', '.join(info['convenios'][:4])}); todas as linhas serão gravadas "
                                   "com o convênio informado.")
            b1, b2 = st.columns([3, 2])
            with b1:
                pronto = bool(arquivo is not None and info and convenio)
                executar = _seguro(st.button, "Executar extração", type="primary", key="btn_exec",
                                   icon=":material/play_arrow:", disabled=not pronto, width="stretch")
            with b2:
                if _seguro(st.button, "Limpar", key="btn_limpar", icon=":material/restart_alt:", width="stretch"):
                    st.session_state.uploader_key += 1
                    st.session_state.ext_vista = "Arquivo"
                    st.session_state.pop("ultima_execucao", None)
                    st.rerun()

            if executar:
                with slot.container():
                    st.markdown(
                        f'<div class="res-top"><span class="pill">EXECUTANDO</span><span class="res-m"><b>{_e(banco)}</b>'
                        f' · {_e(convenio)}</span></div><div class="run-bar"></div>'
                        '<div class="vazio"><b>Processando a planilha...</b>Aplicando as regras e gerando os 4 arquivos.</div>',
                        unsafe_allow_html=True)
                meta = ex.executar(banco, usuario, arquivo.name, conteudo, convenio, vigencia)
                st.session_state.ultima_execucao = meta["id"]
                st.session_state.ext_vista = "Resultado"

    with slot.container():
        vista = st.radio("Vista", ["Arquivo", "Resultado"], horizontal=True, key="ext_vista",
                         label_visibility="collapsed")
        if vista == "Arquivo":
            if info:
                _detalhes_arquivo(info, banco)
            else:
                _sobre_banco(banco, regs)
        else:
            ult = st.session_state.get("ultima_execucao")
            meta = ex.obter(usuario, ult) if ult else None
            if meta:
                _painel(meta, "ext")
                if meta.get("historico") == "falhou":
                    st.markdown('<div class="msg warn">Execução concluída, mas não foi possível gravar no histórico '
                                f'permanente: {_e(meta.get("historico_erro", ""))}</div>', unsafe_allow_html=True)
            else:
                _vazio("Aguardando execução", "Envie a planilha, confira convênio e vigência e clique em Executar extração.")


# ----------------------------------------------------------------------
# Página: Acompanhamento
# ----------------------------------------------------------------------
def pagina_acompanhamento(usuario):
    _titulo("04 / Acompanhamento", "Processos de extração", "Etapas, alertas e downloads de cada execução")
    regs, aviso = ex.historico()
    if aviso:
        st.markdown(f'<div class="msg warn">Histórico permanente indisponível: {_e(aviso)}</div>', unsafe_allow_html=True)
    if not regs:
        _vazio("Nenhum processo ainda", "Use o menu Extração para começar.")
        return

    _kpis([
        ("Processos", _n(len(regs)), "registrados"),
        ("Concluídos", _n(sum(m["status"] == "concluida" for m in regs)), "sem pendências"),
        ("Com alertas", _n(sum(m["status"] == "alertas" for m in regs)), "validar antes de importar"),
        ("Com erro", _n(sum(m["status"] == "erro" for m in regs)), "revisar a planilha"),
    ])

    f1, f2, f3 = st.columns([2, 2, 1.3], vertical_alignment="bottom")
    with f1:
        fb = st.multiselect("Banco", sorted({m["script"] for m in regs}))
    with f2:
        fs = st.multiselect("Status", list(STATUS), format_func=lambda s: STATUS[s][0])
    with f3:
        minhas = st.toggle("Só os meus", value=False)
    vis = [m for m in regs if (not fb or m["script"] in fb) and (not fs or m["status"] in fs)
           and (not minhas or m["usuario"] == usuario)]
    if not vis:
        st.markdown('<div class="msg info">Nenhum processo com esses filtros.</div>', unsafe_allow_html=True)
        return

    esq, dir_ = st.columns([3, 2], gap="medium")
    with esq:
        df = pd.DataFrame([{
            "Data/Hora": _fmt_dh(m["inicio"]), "Banco": m["script"], "Convênio": m["convenio"],
            "Vigência": _fmt_data(m["vigencia"]), "Planilha": m["arquivo_origem"],
            "Status": STATUS.get(m["status"], (m["status"],))[0],
            "Linhas": (m.get("resumo") or {}).get("linhas_origem", 0), "Usuário": m["usuario"],
        } for m in vis])
        st.dataframe(df, hide_index=True, height=470)
    with dir_:
        with _card():
            rot = {m["id"]: f"{_fmt_hm(m['inicio'])} · {m['script']} · {m['convenio']}" for m in vis}
            esc = st.selectbox("Processo", list(rot), format_func=rot.get)
            _painel(next(m for m in vis if m["id"] == esc), "acomp")


# ----------------------------------------------------------------------
# Página: Relatórios
# ----------------------------------------------------------------------
def _df_relatorio(regs):
    linhas = []
    for m in regs:
        r = m.get("resumo") or {}
        ini = _dt(m["inicio"])
        linhas.append(dict(
            id=m["id"], inicio=ini, data=ini.date(), mes=ini.strftime("%Y-%m"), banco=m["script"],
            convenio=m["convenio"], usuario=m["usuario"], planilha=m["arquivo_origem"], status=m["status"],
            linhas=r.get("linhas_origem", 0), regras=r.get("regras", 0), entidade=r.get("entidade", 0),
            tabela=r.get("tabela", 0), arquivos=len(m.get("arquivos") or {}), alertas=_n_prob(m),
            duracao=m.get("duracao_s") or 0))
    return pd.DataFrame(linhas)


def _excel(sheets):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for nome, df in sheets.items():
            df.to_excel(w, sheet_name=nome, index=False)
        for ws in w.book.worksheets:
            ws.freeze_panes = "A2"
            for col in ws.columns:
                tam = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(max(tam + 2, 10), 60)
    return buf.getvalue()


def _rank_de(f, campo, topo=8):
    g = (f.groupby(campo).agg(arquivos=("arquivos", "sum"), planilhas=("id", "count"), linhas=("linhas", "sum"))
         .reset_index().sort_values(["arquivos", "planilhas"], ascending=False).head(topo))
    return [(r[campo], int(r["arquivos"]), f'{int(r["planilhas"])} planilhas · {_n(r["linhas"])} linhas')
            for _, r in g.iterrows()]


def pagina_relatorios(usuario):
    _titulo("05 / Relatórios", "Relatórios e ranking", "Acompanhamento do processo e arquivos gerados, acumulados")
    regs, aviso = ex.historico()
    regs = [m for m in regs if m["status"] != "executando"]
    if armazenamento.modo() == "github":
        st.markdown('<span class="pill ok">HISTÓRICO PERMANENTE ATIVO</span>', unsafe_allow_html=True)
    else:
        st.markdown('<div class="msg warn">Histórico temporário: os números zeram quando o app reinicia. '
                    'Configure o armazenamento permanente em Secrets (bloco [armazenamento]).</div>',
                    unsafe_allow_html=True)
    if aviso:
        st.markdown(f'<div class="msg err">Não foi possível ler o histórico permanente: {_e(aviso)}</div>',
                    unsafe_allow_html=True)
    if not regs:
        _vazio("Sem dados ainda", "Os relatórios são gerados a partir das extrações registradas.")
        return

    df = _df_relatorio(regs)
    por_id = {m["id"]: m for m in regs}
    f1, f2, f3, f4 = st.columns(4)
    with f1:
        fb = st.multiselect("Banco", sorted(df["banco"].unique()))
    with f2:
        fc = st.multiselect("Convênio", sorted(df["convenio"].unique()))
    with f3:
        fu = st.multiselect("Usuário", sorted(df["usuario"].unique()))
    with f4:
        per = st.date_input("Período", value=(df["data"].min(), df["data"].max()), format="DD/MM/YYYY")
    if isinstance(per, (tuple, list)):
        ini_p, fim_p = per[0], (per[1] if len(per) > 1 else per[0])
    else:
        ini_p = fim_p = per

    f = df[(df["data"] >= ini_p) & (df["data"] <= fim_p)]
    for campo, sel in (("banco", fb), ("convenio", fc), ("usuario", fu)):
        if sel:
            f = f[f[campo].isin(sel)]
    if f.empty:
        st.markdown('<div class="msg info">Nenhum registro com esses filtros.</div>', unsafe_allow_html=True)
        return

    ok = int(f["status"].isin(["concluida", "alertas"]).sum())
    _kpis([
        ("Planilhas importadas", _n(len(f)), "no período"),
        ("Arquivos gerados", _n(int(f["arquivos"].sum())), "regras · entidade · tabela · precificação"),
        ("Linhas processadas", _n(int(f["linhas"].sum())), "dos arquivos dos bancos"),
        ("Taxa de sucesso", f"{ok / len(f) * 100:.0f}%", f'{int((f["status"] == "erro").sum())} com erro'),
    ], destaque=1)

    # tabelas de apoio (também usadas na exportação)
    resumo = f.groupby("banco").agg(
        planilhas=("id", "count"), arquivos=("arquivos", "sum"), linhas=("linhas", "sum"),
        regras=("regras", "sum"), entidade=("entidade", "sum"), tabela=("tabela", "sum"),
        alertas=("status", lambda s: int((s == "alertas").sum())),
        erros=("status", lambda s: int((s == "erro").sum())), ultima=("inicio", "max")).reset_index()
    resumo["ultima"] = resumo["ultima"].dt.strftime("%d/%m/%Y %H:%M")
    resumo.columns = ["Banco", "Planilhas importadas", "Arquivos gerados", "Linhas processadas", "Regras",
                      "Entidade", "Tabela", "Com alertas", "Com erro", "Última importação"]
    rank_conv = f.groupby(["banco", "convenio"]).agg(planilhas=("id", "count"), arquivos=("arquivos", "sum"),
                                                     linhas=("linhas", "sum")).reset_index() \
        .sort_values(["arquivos", "planilhas"], ascending=False)
    rank_conv.columns = ["Banco", "Convênio", "Planilhas importadas", "Arquivos gerados", "Linhas processadas"]
    mensal = f.groupby("mes").agg(planilhas=("id", "count"), arquivos=("arquivos", "sum")).reset_index()
    mensal.columns = ["Mês", "Planilhas importadas", "Arquivos gerados"]
    detalhe = f.sort_values("inicio", ascending=False).copy()
    detalhe["inicio"] = detalhe["inicio"].dt.strftime("%d/%m/%Y %H:%M")
    detalhe = detalhe.drop(columns=["id", "data", "mes"])
    detalhe.columns = ["Data/Hora", "Banco", "Convênio", "Usuário", "Planilha", "Status", "Linhas", "Regras",
                       "Entidade", "Tabela", "Arquivos gerados", "Pontos de atenção", "Duração (s)"]
    detalhe["Status"] = detalhe["Status"].map(lambda s: STATUS.get(s, (s,))[0])

    # linhas de arquivos gerados (para ranking por tipo e para a lista)
    arquivos = []
    for _, r in f.iterrows():
        m = por_id[r["id"]]
        disp = ex.arquivos_disponiveis(m)
        for tipo, nome in (m.get("arquivos") or {}).items():
            arquivos.append(dict(m=m, tipo=tipo, nome=nome, disp=tipo in disp))

    t1, t2, t3 = st.tabs(["Ranking", "Processos", "Arquivos gerados"])
    with t1:
        g1, g2, g3 = st.columns(3, gap="medium")
        for col, titulo, campo in ((g1, "Bancos", "banco"), (g2, "Convênios", "convenio"), (g3, "Usuários", "usuario")):
            with col:
                with _card():
                    _sec(f"Ranking · {titulo}")
                    _ranking(_rank_de(f, campo))
        h1, h2 = st.columns([5, 7], gap="medium")
        with h1:
            with _card():
                _sec("Ranking · Tipos de arquivo")
                cont = {}
                for a in arquivos:
                    cont[a["tipo"]] = cont.get(a["tipo"], 0) + 1
                _ranking(sorted([(k, v, "") for k, v in cont.items()], key=lambda x: -x[1]))
        with h2:
            with _card():
                _sec("Atividade por mês")
                st.bar_chart(mensal.set_index("Mês"), color=["#E6E6E6", "#52525b"], height=200)
    with t2:
        p1, p2 = st.columns([4, 8], gap="medium")
        with p1:
            with _card():
                _sec("Situação dos processos")
                cont = {STATUS[s][0]: int((f["status"] == s).sum()) for s in ("concluida", "alertas", "erro")}
                _barra_ops({k: v for k, v in cont.items() if v})
                st.markdown(f'<div class="ks" style="margin-top:.8rem">Tempo médio de processamento: '
                            f'<b style="color:#e4e4e7">{_fmt_dur(float(f["duracao"].mean()))}</b></div>', unsafe_allow_html=True)
        with p2:
            with _card():
                _sec("Linha do tempo")
                itens = []
                for _, r in f.sort_values("inicio", ascending=False).head(10).iterrows():
                    cls = STATUS.get(r["status"], ("", ""))[1]
                    itens.append(
                        f'<div class="fd-i {cls}"><i></i><div><div class="fd-t">{_e(r["banco"])} · {_e(r["convenio"])}</div>'
                        f'<div class="fd-s">{_n(r["linhas"])} linhas · {int(r["arquivos"])} arquivos · {_e(r["usuario"])}'
                        f'{" · " + str(int(r["alertas"])) + " alerta(s)" if r["alertas"] else ""}</div></div>'
                        f'<div class="fd-r">{r["inicio"].strftime("%d/%m %H:%M")} · {_fmt_dur(float(r["duracao"]))}</div></div>')
                st.markdown("".join(itens), unsafe_allow_html=True)
    with t3:
        if not arquivos:
            st.markdown('<div class="msg info">Nenhum arquivo gerado com esses filtros.</div>', unsafe_allow_html=True)
        else:
            st.dataframe(pd.DataFrame([{
                "Gerado em": _fmt_dh(a["m"]["inicio"]), "Banco": a["m"]["script"], "Convênio": a["m"]["convenio"],
                "Tipo": a["tipo"], "Arquivo": a["nome"], "Situação": "Disponível" if a["disp"] else "Expirado",
            } for a in arquivos]), hide_index=True, height=300)
            baixaveis = [a for a in arquivos if a["disp"]][:60]
            if baixaveis:
                c1, c2 = st.columns([4, 1.4], vertical_alignment="bottom")
                with c1:
                    i = st.selectbox("Baixar arquivo disponível", range(len(baixaveis)),
                                     format_func=lambda k: f"{_fmt_dh(baixaveis[k]['m']['inicio'])} · {baixaveis[k]['nome']}")
                a = baixaveis[i]
                with c2:
                    _seguro(st.download_button, "Baixar", ex.ler_arquivo(a["m"]["usuario"], a["m"]["id"], a["nome"]),
                            file_name=a["nome"], mime=XLSX, key=f"arq_{a['m']['id']}_{a['tipo']}",
                            icon=":material/download:", width="stretch")
            st.caption("Os arquivos expiram quando o servidor reinicia. Os dados continuam no histórico.")

    stamp = tema.agora_brt().strftime("%Y%m%d_%H%M")
    e1, e2, _ = st.columns([1.5, 1.5, 3])
    with e1:
        _seguro(st.download_button, "Gerar relatório (.xlsx)",
                _excel({"Resumo por banco": resumo, "Ranking convênios": rank_conv, "Por mês": mensal,
                        "Execuções": detalhe}),
                file_name=f"relatorio_pricing_{stamp}.xlsx", mime=XLSX, key="rel_xlsx",
                icon=":material/download:", width="stretch")
    with e2:
        _seguro(st.download_button, "Baixar detalhe (.csv)", detalhe.to_csv(index=False, sep=";").encode("utf-8-sig"),
                file_name=f"relatorio_pricing_{stamp}.csv", mime="text/csv", key="rel_csv",
                icon=":material/table_view:", width="stretch")


# ----------------------------------------------------------------------
# Entrada
# ----------------------------------------------------------------------
def render(usuario, sair):
    st.markdown("<style>" + tema.CSS_BASE + CSS_PAINEL + "</style>", unsafe_allow_html=True)
    st.markdown(tema.topbar() + tema.rodape(), unsafe_allow_html=True)
    st.session_state.setdefault("pagina", PAGINAS[0])

    with _card():
        c1, c2, c3 = st.columns([3.2, 6.3, 1], vertical_alignment="center")
        c1.markdown(
            '<div class="brand">' + tema.logo(46, 22) + '<div><div class="brand-t">PRICING '
            '<span class="pill">ATIVO</span></div>'
            f'<div class="brand-o">Operador: {_e(usuario)}</div></div></div>', unsafe_allow_html=True)
        with c2:
            st.radio("Navegação", PAGINAS, horizontal=True, key="pagina", label_visibility="collapsed")
        with c3:
            if _seguro(st.button, "Sair", icon=":material/logout:", key="btn_sair", width="stretch"):
                sair()

    {
        "Início": pagina_inicio,
        "Precificação": pagina_precificacao,
        "Extração": pagina_extracao,
        "Acompanhamento": pagina_acompanhamento,
        "Relatórios": pagina_relatorios,
    }[st.session_state.pagina](usuario)
