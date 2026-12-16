"""Histórico acumulativo das execuções (alimenta os relatórios).

O disco do Streamlit Cloud é temporário, então o histórico (só os DADOS das
planilhas importadas e dos arquivos gerados, não os arquivos em si) é gravado
em um arquivo JSON dentro de um repositório PRIVADO do GitHub.

Configuração em Settings > Secrets do app:

    [armazenamento]
    repo   = "seu-usuario/pricing-dados"      # repositório PRIVADO
    token  = "github_pat_xxxxxxxx"            # token com acesso só a esse repositório
    branch = "main"                           # opcional
    arquivo = "historico.json"                # opcional

Sem essa configuração o histórico é gravado em data/historico.json, que some
quando o app reinicia (modo "temporário").
"""

import base64
import json
import threading
import time
from pathlib import Path

import requests
import streamlit as st

LOCAL = Path(__file__).parent / "data" / "historico.json"
_lock = threading.Lock()
_versao = 0  # sobe a cada gravação e invalida o cache de leitura


def _cfg():
    try:
        c = st.secrets.get("armazenamento", None)
        if c and c.get("repo") and c.get("token"):
            return dict(
                repo=str(c["repo"]).strip(),
                token=str(c["token"]).strip(),
                branch=str(c.get("branch", "main")).strip(),
                arquivo=str(c.get("arquivo", "historico.json")).strip(),
            )
    except Exception:  # noqa
        pass
    return None


def modo():
    return "github" if _cfg() else "local"


# ----------------------------------------------------------------------
# GitHub (API de conteúdo)
# ----------------------------------------------------------------------
def _url(cfg):
    return f"https://api.github.com/repos/{cfg['repo']}/contents/{cfg['arquivo']}"


def _hdr(cfg, raw=False):
    return {
        "Authorization": f"Bearer {cfg['token']}",
        "Accept": "application/vnd.github.raw+json" if raw else "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }


def _gh_ler(cfg):
    r = requests.get(_url(cfg), headers=_hdr(cfg), params={"ref": cfg["branch"]}, timeout=20)
    if r.status_code == 404:
        return [], None
    if r.status_code in (401, 403):
        raise RuntimeError("GitHub recusou o token (verifique permissão de Contents: Read and write).")
    r.raise_for_status()
    j = r.json()
    if j.get("content"):
        txt = base64.b64decode(j["content"]).decode("utf-8")
    else:  # arquivo grande: baixa o conteúdo bruto
        r2 = requests.get(_url(cfg), headers=_hdr(cfg, raw=True),
                          params={"ref": cfg["branch"]}, timeout=40)
        r2.raise_for_status()
        txt = r2.content.decode("utf-8")
    return (json.loads(txt) if txt.strip() else []), j["sha"]


def _gh_gravar(cfg, lista, sha, mensagem):
    corpo = {
        "message": mensagem,
        "content": base64.b64encode(
            json.dumps(lista, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        ).decode("ascii"),
        "branch": cfg["branch"],
    }
    if sha:
        corpo["sha"] = sha
    return requests.put(_url(cfg), headers=_hdr(cfg), json=corpo, timeout=40)


# ----------------------------------------------------------------------
# Local (temporário)
# ----------------------------------------------------------------------
def _local_ler():
    try:
        return json.loads(LOCAL.read_text("utf-8"))
    except Exception:  # noqa
        return []


def _local_gravar(lista):
    LOCAL.parent.mkdir(parents=True, exist_ok=True)
    tmp = LOCAL.with_suffix(".tmp")
    tmp.write_text(json.dumps(lista, ensure_ascii=False), encoding="utf-8")
    tmp.replace(LOCAL)


# ----------------------------------------------------------------------
# API pública
# ----------------------------------------------------------------------
def registrar(rec):
    """Acrescenta (ou atualiza, pelo id) um registro no histórico."""
    global _versao
    cfg = _cfg()
    if cfg:
        for tentativa in range(5):
            lista, sha = _gh_ler(cfg)
            lista = [x for x in lista if x.get("id") != rec["id"]] + [rec]
            r = _gh_gravar(cfg, lista, sha, f"Histórico: {rec.get('script')} {rec.get('convenio')} ({rec['id']})")
            if r.status_code in (200, 201):
                _versao += 1
                return
            if r.status_code in (409, 422):  # alguém gravou ao mesmo tempo: tenta de novo
                time.sleep(0.7 * (tentativa + 1))
                continue
            if r.status_code in (401, 403, 404):
                raise RuntimeError(
                    f"GitHub respondeu {r.status_code}. Confira repo, token e permissões em Secrets.")
            r.raise_for_status()
        raise RuntimeError("Não foi possível gravar o histórico (conflito repetido).")
    with _lock:
        lista = [x for x in _local_ler() if x.get("id") != rec["id"]] + [rec]
        _local_gravar(lista)
        _versao += 1


@st.cache_data(ttl=60, show_spinner=False)
def _ler_cache(versao, modo_):
    cfg = _cfg()
    if cfg:
        return _gh_ler(cfg)[0]
    return _local_ler()


def listar():
    """(registros, erro). Em caso de falha de leitura devolve ([], mensagem)."""
    try:
        return list(_ler_cache(_versao, modo())), None
    except Exception as e:  # noqa
        return [], str(e)
