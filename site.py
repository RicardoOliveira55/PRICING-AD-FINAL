import hmac
import time
from pathlib import Path

import streamlit as st

import tema

AQUI = Path(__file__).parent


def _favicon():
    try:
        from PIL import Image

        return Image.open(AQUI / "assets" / "favicon.png")
    except Exception:
        return "🏦"


# O layout muda conforme o estado: acesso centralizado / painel em tela larga.
_logado = st.session_state.get("logado", False)
st.set_page_config(
    page_title="PRICING AD",
    page_icon=_favicon(),
    layout="wide" if _logado else "centered",
    initial_sidebar_state="collapsed",
)

if "logado" not in st.session_state:
    st.session_state.logado = False
if "usuario_atual" not in st.session_state:
    st.session_state.usuario_atual = None
if "tentativas" not in st.session_state:
    st.session_state.tentativas = 0
if "bloqueado_ate" not in st.session_state:
    st.session_state.bloqueado_ate = 0.0

MAX_TENTATIVAS = 5
BLOQUEIO_SEGUNDOS = 60


def verificar_credenciais(usuario_digitado: str, senha_digitada: str) -> bool:
    usuarios = st.secrets.get("usuarios", {})
    senha_correta = usuarios.get(usuario_digitado)
    if not senha_correta:
        return False
    # Comparação em bytes: compare_digest com str só aceita ASCII.
    return hmac.compare_digest(
        str(senha_digitada).encode("utf-8"), str(senha_correta).encode("utf-8")
    )


CSS_LOGIN = """
.block-container {
    padding-top: max(5.2rem, calc(50vh - 300px)); padding-bottom: 5rem;
    padding-left: 1rem; padding-right: 1rem; max-width: calc(400px + 2rem); margin: 0 auto;
}

/* cartão de acesso */
[data-testid="stForm"] {
    background: rgba(17, 17, 20, .80); backdrop-filter: blur(24px); -webkit-backdrop-filter: blur(24px);
    border: 1px solid #1F1F23; border-radius: 16px; padding: 2.5rem;
    box-shadow: 0 24px 60px -15px rgba(0, 0, 0, .85); position: relative; overflow: hidden; width: 100%;
}
[data-testid="stForm"]::before {
    content: ""; position: absolute; top: 0; left: 2rem; right: 2rem; height: 1px;
    background: linear-gradient(to right, transparent, rgba(113, 113, 122, .30), transparent);
}
.lg-head {display: flex; flex-direction: column; align-items: center; text-align: center; margin-bottom: .6rem;}
.lg-head svg {margin-bottom: 1.5rem; transition: transform .5s;}
.lg-head svg:hover {transform: scale(1.03);}
.lg-title {font-size: 1.125rem; font-weight: 500; letter-spacing: .1em; text-transform: uppercase; color: #f4f4f5;}
.lg-sub {font-size: .75rem; color: #71717a; margin-top: .4rem;}

/* campos do acesso */
.stTextInput input {padding: 0 .875rem !important; height: 44px;}
.stTextInput [data-baseweb="input"] {height: 44px;}
.st-key-login_senha input {letter-spacing: .05em;}

/* botão Entrar: brandLight, largura total */
.st-key-btn_entrar, [data-testid="stElementContainer"]:has(> [data-testid="stFormSubmitButton"]),
[data-testid="stFormSubmitButton"], [data-testid="stFormSubmitButton"] > div {
    width: 100% !important; max-width: 100% !important;
}
[data-testid="stFormSubmitButton"] button {
    width: 100% !important; min-height: 44px; margin-top: .4rem; border-radius: 12px !important;
    font-size: .875rem !important;
}
.lg-foot {
    margin-top: .6rem; padding-top: 1.25rem; border-top: 1px solid rgba(31, 31, 35, .8);
    display: flex; justify-content: space-between; gap: 1rem; font-size: 11px; color: #71717a;
}
"""


def _botao(funcao, rotulo, **extra):
    """Botão em largura total; recua se a versão do Streamlit não tiver o parâmetro."""
    for kw in ({"width": "stretch"}, {}):
        try:
            return funcao(rotulo, **extra, **kw)
        except TypeError:
            continue
    return funcao(rotulo)


def tela_login():
    st.markdown("<style>" + tema.CSS_BASE + CSS_LOGIN + "</style>", unsafe_allow_html=True)
    st.markdown(tema.topbar() + tema.rodape(), unsafe_allow_html=True)

    with st.form("login_form", clear_on_submit=False):
        st.markdown(
            '<div class="lg-head">' + tema.logo(78, 38)
            + '<div class="lg-title">PRICING</div>'
            '<div class="lg-sub">Insira suas credenciais corporativas para continuar</div></div>',
            unsafe_allow_html=True,
        )
        aviso = st.empty()
        usuario = st.text_input(
            "E-mail ou Usuário",
            placeholder="usuário ou e-mail corporativo",
            key="login_usuario",
        ).strip()
        senha = st.text_input(
            "Senha",
            type="password",
            placeholder="••••••••••••",
            key="login_senha",
        )
        entrar = _botao(st.form_submit_button, "Entrar  →", key="btn_entrar", type="primary")
        st.markdown(
            '<div class="lg-foot"><span>Acesso exclusivo</span>'
            '<span>Esqueceu a senha? Fale com o administrador</span></div>',
            unsafe_allow_html=True,
        )

        if entrar:
            agora = time.time()
            if not usuario or not senha:
                aviso.error("Preencha seu usuário e senha para autenticar.")
            elif agora < st.session_state.bloqueado_ate:
                restante = int(st.session_state.bloqueado_ate - agora) + 1
                aviso.error(f"Muitas tentativas. Aguarde {restante}s e tente novamente.")
            elif verificar_credenciais(usuario, senha):
                st.session_state.logado = True
                st.session_state.usuario_atual = usuario
                st.session_state.tentativas = 0
                st.rerun()
            else:
                st.session_state.tentativas += 1
                if st.session_state.tentativas >= MAX_TENTATIVAS:
                    st.session_state.tentativas = 0
                    st.session_state.bloqueado_ate = agora + BLOQUEIO_SEGUNDOS
                aviso.error("Usuário ou senha inválidos.")


def sair():
    st.session_state.logado = False
    st.session_state.usuario_atual = None
    st.session_state.pop("ultima_execucao", None)
    st.rerun()


if not st.session_state.logado:
    tela_login()
else:
    import painel

    painel.render(st.session_state.usuario_atual, sair)
