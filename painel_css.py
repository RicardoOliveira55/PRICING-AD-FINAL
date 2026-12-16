"""CSS dos componentes do painel (cartões KPI, ranking, etapas, feed, cartões AD...)."""

CSS_PAINEL = """
.block-container {padding-top: 5rem; padding-bottom: 5rem; max-width: 72rem; padding-left: 1.5rem; padding-right: 1.5rem;}
[data-testid="stVerticalBlock"] {gap: .9rem;}

.up {text-transform: uppercase; letter-spacing: .05em;}
.lbl {font-family: 'JetBrains Mono', monospace !important; font-size: 11px; text-transform: uppercase;
      letter-spacing: .05em; color: #a1a1aa;}
.pill {display: inline-flex; align-items: center; gap: .35rem; padding: 2px 8px; font-size: 10px;
       font-family: 'JetBrains Mono', monospace !important; border-radius: 999px; background: #27272a;
       color: #d4d4d8; border: 1px solid #3f3f46;}
.pill.ok {background: rgba(16, 185, 129, .10); color: #6ee7b7; border-color: rgba(16, 185, 129, .30);}
.pill.warn {background: rgba(245, 158, 11, .10); color: #fcd34d; border-color: rgba(245, 158, 11, .30);}
.pill.err {background: rgba(239, 68, 68, .10); color: #fca5a5; border-color: rgba(239, 68, 68, .30);}

/* cabeçalho do espaço de trabalho */
.brand {display: flex; align-items: center; gap: 1rem;}
.brand-t {display: flex; align-items: center; gap: .5rem; font-size: 1rem; font-weight: 500;
          letter-spacing: .1em; text-transform: uppercase; color: #f4f4f5;}
.brand-o {font-size: .75rem; color: #71717a; margin-top: 2px;}

/* título de página */
.pg-kicker {font-family: 'JetBrains Mono', monospace !important; font-size: 11px; letter-spacing: .05em;
            text-transform: uppercase; color: #71717a;}
.pg-title {font-size: 1.4rem; font-weight: 500; letter-spacing: -.01em; color: #f4f4f5; margin-top: .2rem;}
.pg-sub {font-size: .8rem; color: #71717a; margin-top: .2rem;}
.sec {font-family: 'JetBrains Mono', monospace !important; font-size: 11px; letter-spacing: .05em;
      text-transform: uppercase; color: #a1a1aa; margin-bottom: -.3rem;}

/* cartões numéricos (como os planos do HTML) */
.kpis {display: grid; grid-template-columns: repeat(var(--n, 4), 1fr); gap: .75rem;}
.kpi {background: rgba(9, 9, 11, .70); border: 1px solid #1F1F23; border-radius: 12px; padding: 1rem 1.1rem;
      transition: border-color .2s;}
.kpi:hover {border-color: #3f3f46;}
.kpi.hi {background: #09090B; border-color: rgba(82, 82, 91, .70); box-shadow: 0 0 40px rgba(255, 255, 255, .03);}
.kpi-h {display: flex; justify-content: space-between; align-items: center;}
.kpi-i {font-size: 11px; color: #52525b; font-family: 'JetBrains Mono', monospace !important;}
.kl {font-family: 'JetBrains Mono', monospace !important; font-size: 11px; text-transform: uppercase;
     letter-spacing: .05em; color: #a1a1aa;}
.kv {font-size: 1.6rem; font-weight: 600; color: #f4f4f5; margin-top: .55rem; line-height: 1.1;
     font-variant-numeric: tabular-nums;}
.ks {font-size: .7rem; color: #71717a; margin-top: .3rem;}

/* ranking */
.rk {display: flex; flex-direction: column; gap: .8rem; margin-top: .4rem;}
.rk-row {display: grid; grid-template-columns: 1.7rem 1fr auto; gap: .6rem; align-items: baseline;}
.rk-n {font-family: 'JetBrains Mono', monospace !important; font-size: 11px; color: #52525b;}
.rk-name {font-size: .8rem; color: #d4d4d8; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;}
.rk-v {font-family: 'JetBrains Mono', monospace !important; font-size: .8rem; color: #f4f4f5;}
.rk-bar {grid-column: 2 / 4; height: 3px; background: #1F1F23; border-radius: 999px; margin-top: .3rem;}
.rk-bar i {display: block; height: 100%; background: #52525b; border-radius: 999px;}
.rk-it.top .rk-n {color: #E6E6E6;} .rk-it.top .rk-bar i {background: #E6E6E6;}
.rk-s {font-size: .68rem; color: #52525b; grid-column: 2 / 4; margin-top: -.05rem;}

/* etapas do processo */
.stp {display: flex; margin: .3rem 0 .2rem;}
.stp-i {flex: 1; text-align: center; position: relative; font-size: 10px; color: #52525b;
        font-family: 'JetBrains Mono', monospace !important; text-transform: uppercase; letter-spacing: .04em;}
.stp-i::before {content: ""; position: absolute; top: 5px; left: -50%; width: 100%; height: 1px; background: #27272a;}
.stp-i:first-child::before {display: none;}
.stp-i b {display: block; width: 11px; height: 11px; border-radius: 50%; margin: 0 auto 7px; background: #09090B;
          border: 1px solid #3f3f46; position: relative; z-index: 1;}
.stp-i.ok {color: #a1a1aa;} .stp-i.ok::before {background: #71717a;}
.stp-i.ok b {background: #E6E6E6; border-color: #E6E6E6;}
.stp-i.warn {color: #fcd34d;} .stp-i.warn b {background: #fbbf24; border-color: #fbbf24;}
.stp-i.err {color: #fca5a5;} .stp-i.err b {background: #f87171; border-color: #f87171;}
.stp-i.run b {border-color: #E6E6E6; animation: pulso 1.4s infinite;}

/* feed de atividade */
.fd-i {display: grid; grid-template-columns: 8px 1fr auto; gap: .8rem; align-items: center; padding: .65rem 0;
       border-bottom: 1px solid #1F1F23;}
.fd-i:last-child {border-bottom: none;}
.fd-i i {width: 6px; height: 6px; border-radius: 50%; background: #52525b; display: block;}
.fd-i.ok i {background: rgba(16, 185, 129, .8);} .fd-i.warn i {background: #fbbf24;} .fd-i.err i {background: #f87171;}
.fd-t {font-size: .8rem; color: #d4d4d8;} .fd-s {font-size: .7rem; color: #71717a; margin-top: 1px;}
.fd-r {font-family: 'JetBrains Mono', monospace !important; font-size: 11px; color: #71717a; text-align: right;}

/* cartões AD (simulador) */
.adg {display: grid; grid-template-columns: repeat(5, 1fr); gap: .75rem;}
.adc {background: rgba(9, 9, 11, .70); border: 1px solid #1F1F23; border-radius: 12px; padding: 1rem 1.1rem;}
.adc.hi {background: #09090B; border-color: rgba(82, 82, 91, .70); box-shadow: 0 0 40px rgba(255, 255, 255, .03);}
.adv {font-size: 2rem; font-weight: 600; color: #f4f4f5; margin-top: .6rem; font-variant-numeric: tabular-nums;
      line-height: 1; display: flex; align-items: baseline; gap: .25rem;}
.adv small {font-size: .8rem; color: #71717a; font-weight: 400;}
.adr {font-size: .68rem; color: #71717a; margin-top: .55rem; padding-top: .55rem; border-top: 1px solid #1F1F23;
      font-family: 'JetBrains Mono', monospace !important;}
.calc {display: flex; align-items: center; gap: .6rem; flex-wrap: wrap; font-family: 'JetBrains Mono', monospace !important;
       font-size: .8rem; color: #a1a1aa;}
.calc b {color: #f4f4f5; font-weight: 500;} .calc .op {color: #52525b;}

/* tabela leve em HTML */
.tbl {width: 100%; border-collapse: collapse; font-size: .78rem;}
.tbl th {font-family: 'JetBrains Mono', monospace !important; font-size: 10px; text-transform: uppercase;
         letter-spacing: .05em; color: #71717a; text-align: left; padding: .4rem .5rem; border-bottom: 1px solid #1F1F23;
         font-weight: 500;}
.tbl td {padding: .45rem .5rem; border-bottom: 1px solid rgba(31, 31, 35, .6); color: #d4d4d8;}
.tbl td.n, .tbl th.n {text-align: right; font-family: 'JetBrains Mono', monospace !important;}
.tbl tr:last-child td {border-bottom: none;}

/* barra de operações */
.ops-bar {display: flex; height: 6px; border-radius: 999px; overflow: hidden; background: #1F1F23; gap: 2px;}
.ops-bar span {display: block; height: 100%;}
.ops-leg {display: flex; flex-wrap: wrap; gap: .35rem 1.1rem; margin-top: .6rem; font-size: .75rem; color: #71717a;}
.ops-leg i {display: inline-block; width: 7px; height: 7px; border-radius: 50%; margin-right: .4rem;}
.ops-leg b {color: #f4f4f5; font-weight: 500;}

/* mensagens, estados vazios, barra de execução */
.msg {border-radius: 12px; padding: .75rem 1rem; font-size: .8rem; border: 1px solid;}
.msg.err {background: rgba(69, 10, 10, .40); color: #fca5a5; border-color: rgba(127, 29, 29, .60);}
.msg.warn {background: rgba(69, 52, 10, .30); color: #fcd34d; border-color: rgba(133, 100, 20, .50);}
.msg.info {background: rgba(24, 24, 27, .90); color: #a1a1aa; border-color: #3f3f46;}
.vazio {text-align: center; padding: 2.6rem 1rem; color: #71717a; font-size: .8rem;}
.vazio b {display: block; color: #d4d4d8; font-size: .95rem; font-weight: 500; margin: .7rem 0 .25rem;}
.vazio svg {width: 34px; height: 34px;}
.run-bar {height: 3px; border-radius: 999px; background: #1F1F23; overflow: hidden; position: relative; margin: .4rem 0;}
.run-bar::after {content: ""; position: absolute; inset: 0; width: 40%;
                 background: linear-gradient(90deg, transparent, #E6E6E6, transparent);
                 animation: mover 1.2s ease-in-out infinite;}
@keyframes mover {0% {transform: translateX(-100%);} 100% {transform: translateX(260%);}}

.res-top {display: flex; align-items: center; gap: .7rem; flex-wrap: wrap;}
.res-m {color: #e4e4e7; font-size: .85rem;} .res-m2 {color: #71717a; font-size: .75rem; margin-left: auto;
        font-family: 'JetBrains Mono', monospace !important;}
.res-f {color: #52525b; font-size: .72rem; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
        font-family: 'JetBrains Mono', monospace !important; margin-top: -.3rem;}
.fn {font-size: .66rem; color: #52525b; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; margin-top: -.55rem;
     font-family: 'JetBrains Mono', monospace !important;}
.chips {display: flex; gap: .4rem; flex-wrap: wrap;}

[data-testid="stElementContainer"]:has(> [data-testid="stButton"]),
[data-testid="stElementContainer"]:has(> [data-testid="stDownloadButton"]),
[data-testid="stDownloadButton"], div[data-testid="stButton"] {width: 100% !important;}
.st-key-btn_sair button {color: #a1a1aa;}
.st-key-btn_sair button:hover {border-color: #7f1d1d; color: #fca5a5;}

@media (max-width: 900px) {.kpis {grid-template-columns: repeat(2, 1fr);} .adg {grid-template-columns: repeat(2, 1fr);}}
"""
