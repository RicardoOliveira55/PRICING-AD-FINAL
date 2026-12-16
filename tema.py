"""Design system AD Pricing (baseado no portal HTML enviado).

Paleta: obsidian #09090B, surface #111114, hairline #1F1F23, brandLight #E6E6E6.
Fontes: Inter (texto) e JetBrains Mono (rótulos e números).
"""

import datetime as dt
from zoneinfo import ZoneInfo

TZ = ZoneInfo("America/Sao_Paulo")

FONTES = ("@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600"
          "&family=JetBrains+Mono:wght@400;500&display=swap');")


def logo(largura=78, altura=38, cor="#E6E6E6", glifo="#09090B"):
    """Logo AD (dois blocos com Λ e D), igual ao do HTML."""
    return (
        f'<svg width="{largura}" height="{altura}" viewBox="0 0 164 78" fill="none" '
        'xmlns="http://www.w3.org/2000/svg">'
        f'<path d="M0 0H78V78H16C7.16344 78 0 70.8366 0 62V0Z" fill="{cor}"/>'
        f'<path d="M23.5 57L39 20L54.5 57" stroke="{glifo}" stroke-width="6.5" '
        'stroke-linecap="round" stroke-linejoin="round"/>'
        f'<path d="M86 0H148C156.837 0 164 7.16344 164 16V78H86V0Z" fill="{cor}"/>'
        f'<path d="M108 21.5H122C131.665 21.5 139.5 29.335 139.5 39C139.5 48.665 131.665 56.5 122 56.5H108V21.5Z" '
        f'stroke="{glifo}" stroke-width="6.5" stroke-linejoin="round"/></svg>'
    )


def agora_brt():
    return dt.datetime.now(TZ)


def topbar():
    h = agora_brt().strftime("%H:%M")
    return (
        '<div class="tb"><div class="tb-in">'
        '<div class="tb-l"><span class="dot"></span>'
        '<span class="mono up">AD Pricing Engine v4.2</span></div>'
        f'<div class="tb-r mono"><span>CRIPTOGRAFIA TLS 1.3</span><span class="sep">|</span>'
        f'<span class="clk">{h} BRT</span></div></div></div>'
    )


def rodape():
    return (
        '<div class="ft"><div class="ft-in"><span>© 2026 AD Pricing Systems. Todos os direitos reservados.</span>'
        '<span class="ft-l"><span>Privacidade</span><span>Termos de Uso</span><span>Segurança</span></span>'
        '</div></div>'
    )


# ----------------------------------------------------------------------
# CSS BASE (fundo, tipografia, campos, botões, alertas)
# ----------------------------------------------------------------------
CSS_BASE = FONTES + """
:root {
    --obsidian: #09090B; --surface: #111114; --hairline: #1F1F23; --brand: #E6E6E6;
}
html, body {background: #09090B;}

/* fundo: grade fina + brilho discreto no topo (igual ao HTML) */
.stApp {
    background:
        radial-gradient(ellipse 36rem 14rem at 50% 0, rgba(212, 212, 216, .05), transparent 70%),
        radial-gradient(ellipse 60% 50% at 50% 45%, transparent 65%, #09090B 100%),
        linear-gradient(to right, rgba(39, 39, 42, .55) 1px, transparent 1px) 0 0 / 4rem 4rem,
        linear-gradient(to bottom, rgba(39, 39, 42, .55) 1px, transparent 1px) 0 0 / 4rem 4rem,
        #09090B;
    background-attachment: fixed;
    color: #e4e4e7;
}
.stApp, .stApp p, .stApp div, .stApp button, .stApp input, .stApp textarea, .stApp label,
.stApp li, .stApp td, .stApp th, .stApp h1, .stApp h2, .stApp h3, .stApp h4 {
    font-family: 'Inter', ui-sans-serif, system-ui, sans-serif;
}
.stApp .mono, .stApp .mono * {font-family: 'JetBrains Mono', ui-monospace, monospace !important;}
::selection {background: #e4e4e7; color: #09090B;}

/* esconde elementos nativos do Streamlit */
#MainMenu, footer, [data-testid="stToolbarActions"], [data-testid="stMainMenu"],
[data-testid="stAppDeployButton"], [data-testid="stDeployButton"], [data-testid="stSidebar"],
[data-testid="stSidebarCollapsedControl"], [data-testid="stExpandSidebarButton"] {display: none !important;}
header[data-testid="stHeader"] {background: transparent; pointer-events: none; height: 2.6rem;}

/* barra superior de status e rodapé fixos */
.tb, .ft {position: fixed; left: 0; right: 0; z-index: 100; pointer-events: none;}
.tb {top: 0;} .ft {bottom: 0;}
.tb-in, .ft-in {max-width: 72rem; margin: 0 auto; padding: 1.5rem; display: flex;
                align-items: center; justify-content: space-between; font-size: 11px;}
.tb-in {color: #71717a;}
.ft-in {color: #52525b; padding-top: .9rem; padding-bottom: .9rem;}
.tb-l {display: flex; align-items: center; gap: .65rem;}
.tb-r {display: flex; align-items: center; gap: 1.5rem;}
.tb .up {letter-spacing: .05em; text-transform: uppercase;}
.tb .sep {color: #3f3f46;} .tb .clk {color: #a1a1aa;}
.ft-l {display: flex; gap: 1.25rem;}
.dot {width: 6px; height: 6px; border-radius: 50%; background: rgba(16, 185, 129, .8);
      animation: pulso 2s cubic-bezier(.4, 0, .6, 1) infinite;}
@keyframes pulso {50% {opacity: .45;}}

/* rótulos dos campos */
[data-testid="stWidgetLabel"] p {
    font-size: 11px !important; font-weight: 500 !important; text-transform: uppercase;
    letter-spacing: .05em; color: #a1a1aa !important;
}

/* campos: todas as camadas na mesma cor (evita o tom marrom padrão) */
[data-testid="stTextInputRootElement"], [data-testid="stNumberInputContainer"],
[data-baseweb="input"], [data-baseweb="base-input"], [data-baseweb="input"] > div,
[data-baseweb="select"] > div, [data-testid="stDateInputField"], [data-baseweb="textarea"] {
    background-color: #09090B !important;
}
[data-baseweb="input"], [data-baseweb="select"] > div, [data-baseweb="textarea"] {
    border: 1px solid #1F1F23 !important; border-radius: 12px !important;
    box-shadow: none !important; transition: border-color .2s;
}
[data-baseweb="input"]:hover, [data-baseweb="select"] > div:hover {border-color: #3f3f46 !important;}
[data-baseweb="input"]:focus-within, [data-baseweb="select"] > div:focus-within,
[data-baseweb="textarea"]:focus-within {border-color: #a1a1aa !important; box-shadow: none !important;}
[data-baseweb="input"] input, [data-baseweb="select"] input {
    color: #f4f4f5 !important; -webkit-text-fill-color: #f4f4f5 !important; font-size: .875rem;
}
input::placeholder {color: #52525b !important; -webkit-text-fill-color: #52525b !important; opacity: 1;}
[data-baseweb="input"] button {background: transparent !important; color: #71717a !important;}
[data-baseweb="input"] button:hover {color: #e4e4e7 !important;}
[data-baseweb="popover"] ul, [data-baseweb="menu"] {background-color: #111114 !important;}
[data-baseweb="menu"] li:hover {background-color: #1F1F23 !important;}
[data-baseweb="tag"] {background-color: #27272a !important; border-radius: 8px !important;}

/* botões: secundário (hairline) e primário (brandLight) */
.stButton > button, [data-testid="stDownloadButton"] > button, [data-testid="stPopover"] > button {
    background: transparent; color: #d4d4d8; border: 1px solid #1F1F23; border-radius: 12px;
    font-size: .8rem; font-weight: 500; padding: .55rem 1rem; transition: all .2s;
}
.stButton > button:hover, [data-testid="stDownloadButton"] > button:hover,
[data-testid="stPopover"] > button:hover {border-color: #71717a; color: #ffffff; background: transparent;}
.stButton > button:disabled {opacity: .4;}
.stButton > button[kind="primary"], .stButton > button[data-testid="stBaseButton-primary"],
[data-testid="stFormSubmitButton"] button[kind="primary"],
[data-testid="stFormSubmitButton"] button[data-testid="stBaseButton-primary"] {
    background: #E6E6E6; color: #09090B; border: none;
    box-shadow: 0 0 25px rgba(230, 230, 230, .08);
}
.stButton > button[kind="primary"]:hover, .stButton > button[data-testid="stBaseButton-primary"]:hover,
[data-testid="stFormSubmitButton"] button[kind="primary"]:hover,
[data-testid="stFormSubmitButton"] button[data-testid="stBaseButton-primary"]:hover {
    background: #ffffff; color: #09090B;
}
.stButton > button[kind="primary"] p, .stButton > button[data-testid="stBaseButton-primary"] p,
[data-testid="stFormSubmitButton"] button p {color: #09090B !important; font-weight: 500;}
.stButton > button p, [data-testid="stDownloadButton"] > button p {font-size: .8rem;}

/* alerta de erro discreto (igual ao banner do HTML) */
[data-testid="stAlert"] {
    background: rgba(69, 10, 10, .40) !important; border: 1px solid rgba(127, 29, 29, .60) !important;
    border-radius: 12px !important; color: #fca5a5 !important; font-size: .75rem;
}
[data-testid="stAlert"] * {color: #fca5a5 !important;}

/* seleção segmentada (st.radio horizontal) = botões do HTML (Mensal/Anual) */
[data-testid="stRadio"] [role="radiogroup"] {
    background: #09090B; border: 1px solid #1F1F23; border-radius: 12px; padding: 4px;
    display: inline-flex; flex-wrap: wrap; gap: 2px;
}
[data-testid="stRadio"] label[data-baseweb="radio"] {
    margin: 0; padding: 6px 14px; border-radius: 8px; color: #71717a; cursor: pointer;
    transition: color .2s, background .2s;
}
[data-testid="stRadio"] label[data-baseweb="radio"] > div:first-child {display: none;}
[data-testid="stRadio"] label[data-baseweb="radio"]:hover {color: #d4d4d8;}
[data-testid="stRadio"] label[data-baseweb="radio"]:has(input:checked) {background: #27272a; color: #f4f4f5;}
[data-testid="stRadio"] label[data-baseweb="radio"] p {font-size: .75rem; font-weight: 500; color: inherit !important;}

/* abas */
.stTabs [data-baseweb="tab-list"] {gap: .25rem; border-bottom: 1px solid #1F1F23;}
.stTabs [data-baseweb="tab"] {color: #71717a; padding: .5rem 1rem; font-size: .8rem;}
.stTabs [aria-selected="true"] {color: #f4f4f5;}
.stTabs [data-baseweb="tab-highlight"] {background-color: #E6E6E6;}

/* cartões de vidro (iguais ao card do HTML) */
[data-testid="stVerticalBlockBorderWrapper"] {
    background: rgba(17, 17, 20, .80); backdrop-filter: blur(24px); -webkit-backdrop-filter: blur(24px);
    border: 1px solid #1F1F23 !important; border-radius: 16px;
    box-shadow: 0 24px 60px -15px rgba(0, 0, 0, .85); position: relative; overflow: hidden;
}
[data-testid="stVerticalBlockBorderWrapper"]::before {
    content: ""; position: absolute; top: 0; left: 2rem; right: 2rem; height: 1px; z-index: 2;
    background: linear-gradient(to right, transparent, rgba(113, 113, 122, .30), transparent);
}
[data-testid="stDataFrame"] {border: 1px solid #1F1F23; border-radius: 12px; overflow: hidden;}
[data-testid="stFileUploaderDropzone"] {
    background: #09090B; border: 1px dashed #27272a; border-radius: 12px; padding: .7rem .9rem;
}
[data-testid="stFileUploaderDropzone"]:hover {border-color: #52525b;}
"""
