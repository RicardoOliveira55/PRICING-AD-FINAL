"""Execução dos scripts e histórico (acompanhamento) em disco.

Cada execução fica em  data/execucoes/<usuario>/<id>/
    meta.json    -> status, parâmetros, resumo e nomes dos arquivos
    origem.xlsx  -> planilha enviada
    saida/       -> arquivos gerados pelo script

Atenção: no Streamlit Community Cloud o disco é temporário (some ao reiniciar
ou republicar o app). Os ARQUIVOS expiram, mas os DADOS de cada execução são
copiados para o histórico permanente (armazenamento.py) e alimentam os relatórios.
"""

import datetime as dt
import hashlib
import importlib
import io
import json
import re
import shutil
import tempfile
import time
import traceback
import uuid
import zipfile
from pathlib import Path
from zoneinfo import ZoneInfo

import armazenamento

BASE = Path(__file__).parent / "data" / "execucoes"
TZ = ZoneInfo("America/Sao_Paulo")
ID_RE = re.compile(r"^\d{8}-\d{6}-[0-9a-f]{6}$")
TIPOS = ("REGRAS", "ENTIDADE", "TABELA", "PRECIFICAÇÃO")

# Para incluir outro banco: copie o script para conversores/ e registre aqui.
# O módulo precisa ter: ler_origem, destinos e processar (mesma assinatura do DIGIO/DAYCOVAL).
# valores_distintos / data_inicio_arquivo / carregar_convenios são opcionais.
SCRIPTS = {
    "DIGIO": {
        "modulo": "conversores.digio",
        "descricao": "Condições comerciais da DIGIO (INSS, TJ GO e outros convênios).",
        "entrada": "Planilha de condições comerciais (.xlsx), cabeçalho localizado por nome de coluna.",
        "leitura": [
            "Cabeçalho localizado por nome de coluna, em qualquer aba ou linha.",
            "FLAT vem de REM. A VISTA; FLAT2 de REM. A VISTA SALDO PORT (Portabilidade e Refin da Portabilidade).",
            "Bônus de PARCELADA: abaixo de 6,00 = 1,0 e a partir de 6,00 = 1,5.",
            "Convênio e data de início são lidos do próprio arquivo do banco.",
        ],
    },
    "DAYCOVAL": {
        "modulo": "conversores.daycoval",
        "descricao": "Tabelas do DAYCOVAL (GOV RJ, AMAZONPREV, SIAPE e outros convênios).",
        "entrada": "Planilha de tabelas do banco (.xlsx) com blocos TAXA / PRAZO / À VISTA / DIFERIDO.",
        "leitura": [
            "Tabelas localizadas pelos cabeçalhos TAXA, PRAZO, À VISTA e DIFERIDO, em qualquer posição.",
            "Produtos: NORMAL, FLEX n, Tabelão NK, M.I, AUMENTO, ESPÉCIE 32/92, ESPECIAL, RECUP, SO PORT.",
            "FLAT = À VISTA; havendo DIFERIDO, a PARCELADA duplica todas as linhas na Entidade.",
            "O convênio não vem no arquivo: confirme na caixa de convênio (sugestão pelo nome do arquivo).",
        ],
    },
}


def agora():
    return dt.datetime.now(TZ)


def carregar(chave):
    return importlib.import_module(SCRIPTS[chave]["modulo"])


def _slug(usuario):
    return re.sub(r"[^A-Za-z0-9_.-]", "_", usuario or "anonimo")


def _pasta_usuario(usuario):
    return BASE / _slug(usuario)


def _pasta_exec(usuario, exec_id):
    if not ID_RE.match(exec_id or ""):
        raise ValueError("Identificador de execução inválido.")
    return _pasta_usuario(usuario) / exec_id


def _gravar_meta(pasta, meta):
    tmp = pasta / "meta.json.tmp"
    tmp.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(pasta / "meta.json")


def _num(v):
    """Converte '5,5' / 5.5 / '84' em float; None se não der."""
    try:
        return float(str(v).replace(",", ".").replace("%", "").strip())
    except Exception:  # noqa
        return None


def _faixa(valores):
    v = [x for x in (_num(i) for i in valores) if x is not None]
    return (min(v), max(v)) if v else (None, None)


def _contar(itens):
    c = {}
    for i in itens:
        i = str(i).strip() if i not in (None, "") else "(vazio)"
        c[i] = c.get(i, 0) + 1
    return dict(sorted(c.items(), key=lambda kv: (-kv[1], kv[0])))


def _detalhes(mod, origem):
    """Resumo detalhado da planilha do banco (operações, produtos, prazos, remuneração)."""
    linhas = origem["linhas"]
    det = dict(avisos=list(origem.get("avisos") or []))
    if "idx" in origem:  # layout DIGIO: linhas brutas + mapa de colunas
        val = lambda row, campo: mod.valor(origem, row, campo)  # noqa: E731
        produtos = [val(r, "nome_produto") for r in linhas]
        ops = []
        for p in produtos:
            try:
                ops.append(mod.classificar_operacao(p))
            except Exception:  # noqa
                ops.append("NÃO CLASSIFICADO")
        det["por_operacao"] = _contar(ops)
        det["por_produto"] = _contar(produtos)
        det["prazo_min"], det["prazo_max"] = _faixa([val(r, "prazo") for r in linhas])
        det["remun_min"], det["remun_max"] = _faixa([val(r, "rem_vista") for r in linhas])
        det["tabelas"] = len({str(val(r, "tabela")).strip() for r in linhas if val(r, "tabela") is not None})
        det["com_diferido"] = sum(1 for r in linhas if _num(val(r, "rem_prazo")))
    else:  # layout DAYCOVAL: [BANCO, PRODUTO, OPERAÇÃO, FORMALIZAÇÃO, CÓDIGO+TAXA, DE, ATÉ, À VISTA, DIFERIDO]
        det["por_operacao"] = _contar([r[2] for r in linhas])
        det["por_produto"] = _contar([r[1] for r in linhas])
        pmin, _ = _faixa([r[5] for r in linhas])
        _, pmax = _faixa([r[6] for r in linhas])
        det["prazo_min"], det["prazo_max"] = pmin, pmax
        det["remun_min"], det["remun_max"] = _faixa([r[7] for r in linhas])
        det["tabelas"] = len({r[4] for r in linhas})
        det["com_diferido"] = sum(1 for r in linhas if str(r[8]).strip())
    return det


def analisar_planilha(chave, nome, conteudo):
    """Lê a planilha só para sugerir convênio/data e detalhar o arquivo (não gera arquivos)."""
    mod = carregar(chave)
    tmp = Path(tempfile.mkdtemp())
    try:
        caminho = tmp / (Path(nome).name or "origem.xlsx")
        caminho.write_bytes(conteudo)
        origem = mod.ler_origem(str(caminho))
        if hasattr(mod, "valores_distintos"):
            convenios = mod.valores_distintos(origem, "empregador")
        else:  # bancos em que o convênio não vem no arquivo: sugestão pelo nome
            convenios = []
            try:
                palpite = mod.palpite_convenio(str(caminho), mod.carregar_convenios())
                convenios = [palpite] if palpite else []
            except Exception:  # noqa
                pass
        data = mod.data_inicio_arquivo(origem) if hasattr(mod, "data_inicio_arquivo") else None
        if isinstance(data, dt.datetime):
            data = data.date()
        conhecidos = []
        try:
            conhecidos = mod.carregar_convenios() if hasattr(mod, "carregar_convenios") else []
        except Exception:  # noqa
            pass
        return dict(
            convenios=convenios, conhecidos=conhecidos, data_arquivo=data,
            linhas=len(origem["linhas"]), tamanho=len(conteudo), nome=Path(nome).name,
            detalhes=_detalhes(mod, origem),
        )
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def executar(chave, usuario, nome_origem, conteudo, convenio, vigencia):
    """Roda o script e registra a execução. Nunca levanta exceção: o erro vai no meta."""
    mod = carregar(chave)
    inicio = agora()
    exec_id = f"{inicio:%Y%m%d-%H%M%S}-{uuid.uuid4().hex[:6]}"
    pasta = _pasta_exec(usuario, exec_id)
    saida = pasta / "saida"
    saida.mkdir(parents=True)
    (pasta / "origem.xlsx").write_bytes(conteudo)

    meta = dict(
        id=exec_id, usuario=usuario, script=chave, arquivo_origem=nome_origem,
        convenio=convenio, vigencia=vigencia.isoformat(), inicio=inicio.isoformat(),
        fim=None, duracao_s=None, status="executando", arquivos={}, resumo={},
        origem_bytes=len(conteudo), origem_sha=hashlib.sha256(conteudo).hexdigest()[:16],
    )
    _gravar_meta(pasta, meta)

    t0 = time.perf_counter()
    try:
        vig = dt.datetime.combine(vigencia, dt.time())
        res = mod.processar(str(pasta / "origem.xlsx"), convenio, vig, str(saida))
        meta["arquivos"] = {tipo: Path(p).name for tipo, p in res["arquivos"].items()}
        padrao = dict(linhas_origem=0, regras=0, entidade=0, tabela=0,
                      por_op={}, flat2=0, erros=0, problemas=[])
        meta["resumo"] = {k: res.get(k, v) for k, v in padrao.items()}
        meta["resumo"]["n_problemas"] = len(res["problemas"])
        meta["status"] = "alertas" if res["problemas"] else "concluida"
    except Exception as e:  # noqa
        meta["status"] = "erro"
        meta["erro"] = str(e) or e.__class__.__name__
        meta["traceback"] = traceback.format_exc()[-3000:]
    meta["fim"] = agora().isoformat()
    meta["duracao_s"] = round(time.perf_counter() - t0, 2)
    _gravar_meta(pasta, meta)
    try:  # histórico permanente (não pode derrubar a execução)
        armazenamento.registrar(compactar(meta))
        meta["historico"] = armazenamento.modo()
    except Exception as e:  # noqa
        meta["historico"] = "falhou"
        meta["historico_erro"] = str(e)[:300]
    _gravar_meta(pasta, meta)
    return meta


def compactar(meta):
    """Versão enxuta da execução, guardada no histórico permanente."""
    rec = {k: meta.get(k) for k in (
        "id", "usuario", "script", "arquivo_origem", "origem_bytes", "origem_sha",
        "convenio", "vigencia", "inicio", "fim", "duracao_s", "status", "arquivos")}
    r = dict(meta.get("resumo") or {})
    r["problemas"] = (r.get("problemas") or [])[:20]
    rec["resumo"] = r
    if meta.get("erro"):
        rec["erro"] = str(meta["erro"])[:300]
    return rec


def obter(usuario, exec_id):
    try:
        return json.loads((_pasta_exec(usuario, exec_id) / "meta.json").read_text("utf-8"))
    except Exception:  # noqa
        return None


def _listar_locais():
    metas = []
    if BASE.exists():
        for du in BASE.iterdir():
            if not du.is_dir():
                continue
            for d in du.iterdir():
                if d.is_dir() and ID_RE.match(d.name):
                    try:
                        m = json.loads((d / "meta.json").read_text("utf-8"))
                    except Exception:  # noqa
                        continue
                    # execução que ficou "executando" por muito tempo foi interrompida
                    if m.get("status") == "executando":
                        ini = dt.datetime.fromisoformat(m["inicio"])
                        if (agora() - ini).total_seconds() > 1800:
                            m["status"] = "erro"
                            m["erro"] = "Execução interrompida."
                    metas.append(m)
    return metas


def historico():
    """(registros, aviso): histórico permanente + execuções locais, mais recentes primeiro."""
    reg, aviso = armazenamento.listar()
    por_id = {r["id"]: dict(r) for r in reg}
    for m in _listar_locais():
        base = por_id.get(m["id"], {})
        base.update(m)  # o registro local tem mais detalhes
        por_id[m["id"]] = base
    lista = list(por_id.values())
    for m in lista:
        m["_disp"] = bool(arquivos_disponiveis(m))
    return sorted(lista, key=lambda m: m["inicio"], reverse=True), aviso


def arquivos_disponiveis(meta):
    """{tipo: nome} dos arquivos que ainda existem no disco do servidor."""
    saida = _pasta_usuario(meta.get("usuario")) / meta["id"] / "saida"
    return {t: n for t, n in (meta.get("arquivos") or {}).items()
            if (saida / Path(n).name).exists()}


def ler_arquivo(usuario, exec_id, nome):
    """Bytes de um arquivo gerado (só nomes registrados no meta)."""
    meta = obter(usuario, exec_id)
    if not meta or nome not in meta.get("arquivos", {}).values():
        return None
    p = _pasta_exec(usuario, exec_id) / "saida" / Path(nome).name
    return p.read_bytes() if p.exists() else None


def ler_origem_bytes(usuario, exec_id):
    p = _pasta_exec(usuario, exec_id) / "origem.xlsx"
    return p.read_bytes() if p.exists() else None


def zip_bytes(usuario, exec_id):
    meta = obter(usuario, exec_id)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for nome in (meta or {}).get("arquivos", {}).values():
            dados = ler_arquivo(usuario, exec_id, nome)
            if dados is not None:
                z.writestr(nome, dados)
    return buf.getvalue()


def excluir(usuario, exec_id):
    shutil.rmtree(_pasta_exec(usuario, exec_id), ignore_errors=True)
