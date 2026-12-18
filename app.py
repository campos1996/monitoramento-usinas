"""
Monitoramento Usinas — bioenergia

Junta a capacidade autorizada de produção de etanol (ANP) e os resultados das maiores empresas de
bioenergia (Valor 1000). Usa somente as duas fontes e estatística descritiva.

Arquivos (na raiz do repositório ou em qualquer subpasta):
  • Etanol_Capacidade_*.csv     → ANP – Painel Dinâmico de Produtores de Etanol (todos os CSVs são somados)
  • *.xlsx                      → Lista Valor 1000 (usa o arquivo mais recente pelo nome)
  • mapa_empresas.csv           → vínculo entre a empresa do Valor e a raiz do CNPJ na ANP
  • grupos_monitoramento.csv    → grupos de usinas monitoradas (colunas: Grupo, Empresa)
"""
from __future__ import annotations

import io
import re
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="Monitoramento Usinas", page_icon="🌾", layout="wide")

RAIZ = Path(__file__).parent


def _eh_celular() -> bool:
    try:
        ua = st.context.headers.get("User-Agent", "") or ""
    except Exception:
        ua = ""
    return any(k in ua for k in ("iPhone", "Android", "Mobile", "iPad"))


COMPACTO = _eh_celular()

# Identidade "revista": preto de tinta, um azul de destaque e cinzas suaves sobre branco
INK, MUTED, LINE, MID = "#16181B", "#6A6F76", "#E6E8EB", "#B5B9BF"
DESTAQUE = "#1F4E8C"        # usinas monitoradas
NEGATIVO = "#A32020"
COR_CAPA = "#0F2A4A"

st.markdown(
    f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Schibsted+Grotesk:wght@400;500;600;700;800&family=Newsreader:ital,opsz,wght@0,6..72,400;0,6..72,500;1,6..72,400&display=swap');
html, body, .stApp, button, input, select, textarea {{ font-family: 'Schibsted Grotesk', 'Segoe UI', system-ui, sans-serif; }}
.stApp {{ background: #FFFFFF; }}
.block-container {{ padding-top: 2.4rem; max-width: 1240px; }}
.capa {{ background: {COR_CAPA}; color: #FFFFFF; padding: 48px 56px 40px; margin: 0 0 32px; }}
.kick {{ font-size: 14px; font-weight: 600; color: rgba(255,255,255,0.72); display: flex; gap: 10px; }}
.kick b {{ color: #FFFFFF; font-weight: 600; }}
.tg-t {{ font-size: 52px; font-weight: 800; color: #FFFFFF; line-height: 1.04; letter-spacing: -0.03em; margin: 14px 0 14px; }}
.tg-d {{ font-family: 'Newsreader', Georgia, serif; font-size: 21px; line-height: 1.5; color: rgba(255,255,255,0.88); max-width: 780px; margin: 0 0 16px; }}
.tg-m {{ font-size: 13px; color: rgba(255,255,255,0.68); }}
div[data-testid="stDownloadButton"] button {{ font-size: 12.5px; padding: 2px 12px; min-height: 30px; }}
.kpis {{ display: grid; grid-template-columns: repeat(6, minmax(0, 1fr)); border-top: 1px solid {INK}; border-bottom: 1px solid {LINE}; margin: 4px 0 28px; }}
.kpi {{ padding: 16px 16px 16px 0; min-width: 0; }}
.kpi .l {{ font-size: 12.5px; color: {MUTED}; }}
.kpi .v {{ font-size: 24px; font-weight: 700; color: {INK}; font-variant-numeric: tabular-nums; line-height: 1.3; letter-spacing: -0.01em; white-space: nowrap; }}
.kpi .n {{ font-size: 12px; color: {MUTED}; }}
@media (max-width: 1000px) {{ .kpis {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }} }}
.lead {{ font-family: 'Newsreader', Georgia, serif; font-size: 20px; line-height: 1.7; color: #2C3036; max-width: 820px; margin: 0 0 26px; }}
.fig {{ font-size: 12px; font-weight: 600; color: {MUTED}; margin-top: 22px; }}
.figt {{ font-size: 19px; font-weight: 700; color: {INK}; letter-spacing: -0.01em; }}
.figs {{ font-family: 'Newsreader', Georgia, serif; font-size: 16px; color: #4A5057; margin-bottom: 4px; }}
.src {{ font-size: 11.5px; color: {MUTED}; margin: -4px 0 18px; }}
.note {{ font-family: 'Newsreader', Georgia, serif; font-size: 17px; color: #3A3E44; line-height: 1.6; max-width: 820px; }}
.h2 {{ font-size: 26px; font-weight: 700; color: {INK}; letter-spacing: -0.015em; margin: 36px 0 10px; padding-top: 26px; border-top: 1px solid {LINE}; }}
.sumline {{ font-size: 14px; color: {MUTED}; margin: 6px 0 12px; }}
[role="tablist"] {{ gap: 6px; border-bottom: 2px solid {LINE}; margin-bottom: 10px; }}
[data-testid="stTab"], [role="tab"] {{ padding: 12px 22px !important; min-height: 52px; border-radius: 6px 6px 0 0; }}
[data-testid="stTab"] p, [role="tab"] p {{ font-size: 18px !important; font-weight: 600 !important; }}
[data-testid="stTab"][aria-selected="true"], [role="tab"][aria-selected="true"] {{ background: #EEF3FA; }}
[data-testid="stTab"][aria-selected="true"] p, [role="tab"][aria-selected="true"] p {{ color: {DESTAQUE} !important; }}
div[data-testid="stDataFrame"] {{ border-top: 1px solid {INK}; }}
@media (max-width: 640px) {{
  .block-container {{ padding: 2.6rem 0.9rem 2rem; }}
  .capa {{ padding: 28px 22px 24px; margin-bottom: 24px; }}
  .tg-t {{ font-size: 30px; }}
  .tg-d {{ font-size: 17px; }}
  .kpi .v {{ font-size: 18px; white-space: normal; }}
  .lead {{ font-size: 16px; line-height: 1.6; }}
  .figt {{ font-size: 16px; }}
  .figs, .note {{ font-size: 14.5px; }}
  .h2 {{ font-size: 20px; margin-top: 26px; padding-top: 18px; }}
  [data-testid="stTab"], [role="tab"] {{ padding: 8px 12px !important; min-height: 44px; }}
  [data-testid="stTab"] p, [role="tab"] p {{ font-size: 15px !important; }}
}}
</style>
""",
    unsafe_allow_html=True,
)

GRUPO_PADRAO = {"Grupo principal": ["Cocal", "Grupo CMAA", "Uisa", "Usina Caeté", "Usina Batatais",
                                    "Usina Santa Fé", "Usina Coruripe"]}
NOVO = "➕ Criar novo grupo"
MEDIDAS = {"soma": "Anidro + hidratado", "hidratado": "Hidratado", "anidro": "Anidro"}
FONTE_ANP = "ANP, Painel Dinâmico de Produtores de Etanol (Simp)"


# ---------------------------------------------------------------------------
# Formatação
# ---------------------------------------------------------------------------
def num_br(v, dec=0) -> str:
    try:
        if v is None or pd.isna(v):
            return "—"
    except (TypeError, ValueError):
        return "—"
    return f"{float(v):,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def mm(v) -> str:
    """Valor em R$ milhões em texto: R$ 65,8 bi / R$ 899,5 mi."""
    if v is None or pd.isna(v):
        return "—"
    return f"R$ {num_br(v / 1000, 1)} bi" if abs(v) >= 1000 else f"R$ {num_br(v, 1)} mi"


def pct(v, dec=1, fracao=True) -> str:
    if v is None or pd.isna(v):
        return "—"
    return f"{num_br(v * 100 if fracao else v, dec)}%"


def var_pct(v, v0) -> str:
    if pd.isna(v) or pd.isna(v0) or v0 == 0:
        return "—"
    d = (v - v0) / abs(v0) * 100
    return f"{'+' if d >= 0 else ''}{num_br(d, 1)}%"


def sinal(v, dec=0, suf="") -> str:
    return "—" if pd.isna(v) else f"{'+' if v >= 0 else ''}{num_br(v, dec)}{suf}"


def mes_txt(d) -> str:
    return f"{d:%m/%Y}"


# ---------------------------------------------------------------------------
# Dados
# ---------------------------------------------------------------------------
def localizar_arquivos():
    ignorar = {".git", ".venv", "venv", "__pycache__", ".streamlit"}
    todos = [f for f in RAIZ.rglob("*") if f.is_file() and not (set(f.relative_to(RAIZ).parts) & ignorar)]
    anp, mapa, grupos = [], None, None
    for f in todos:
        if f.suffix.lower() != ".csv":
            continue
        nome = f.name.lower()
        if nome == "mapa_empresas.csv":
            mapa = f
        elif nome == "grupos_monitoramento.csv":
            grupos = f
        else:
            try:
                if "Capacidade Produ" in f.open(encoding="utf-8-sig").readline():
                    anp.append(f)
            except Exception:
                pass
    valor = [f for f in todos if f.suffix.lower() == ".xlsx" and not f.name.startswith("~$")]
    return tuple(sorted(anp)), tuple(sorted(valor, key=lambda f: f.name)), mapa, grupos


@st.cache_data(show_spinner="Carregando dados da ANP…")
def carregar_anp(arquivos):
    if not arquivos:
        raise FileNotFoundError("nenhum CSV da ANP encontrado (arquivos Etanol_Capacidade_*.csv)")
    partes = []
    for f in arquivos:
        d = pd.read_csv(f, dtype={"CNPJ": str}, encoding="utf-8-sig")
        d.columns = ["mes", "razao", "cnpj", "regiao", "uf", "municipio", "anidro", "hidratado"]
        partes.append(d)
    d = pd.concat(partes, ignore_index=True)
    d["cnpj"] = d["cnpj"].str.replace(r"\D", "", regex=True).str.zfill(14)
    d["data"] = pd.to_datetime("01/" + d["mes"].astype(str), format="%d/%m/%Y")
    d = d.drop_duplicates(["data", "cnpj"], keep="last")
    d["raiz"] = d["cnpj"].str[:8]
    for c in ("anidro", "hidratado"):
        d[c] = pd.to_numeric(d[c], errors="coerce").fillna(0)
    d["soma"] = d["anidro"] + d["hidratado"]
    return d


@st.cache_data(show_spinner=False)
def carregar_valor(arquivos):
    if not arquivos:
        raise FileNotFoundError("nenhuma planilha do Valor 1000 (.xlsx) encontrada")
    arq = arquivos[-1]
    bruto = pd.read_excel(arq, header=None)
    anos = bruto.iloc[1, :2].tolist()
    v = bruto.iloc[2:, :9].copy()
    v.columns = ["class_atual", "class_ant", "empresa", "sede", "setor", "receita", "var_receita", "lucro", "var_lucro"]
    v = v.dropna(subset=["empresa"])
    v["empresa"] = v["empresa"].astype(str).str.strip()
    for c in ("class_atual", "class_ant", "receita", "var_receita", "lucro", "var_lucro"):
        v[c] = pd.to_numeric(v[c], errors="coerce")
    v["margem"] = (v["lucro"] / v["receita"]).where(v["receita"] > 0)
    edicao = re.search(r"(20\d\d)", arq.name)
    return v.drop_duplicates("empresa").reset_index(drop=True), {
        "arquivo": arq.name, "edicao": edicao.group(1) if edicao else "", "ano_atual": anos[0], "ano_ant": anos[1]}


@st.cache_data(show_spinner=False)
def carregar_mapa(caminho):
    if caminho is None:
        return pd.DataFrame(columns=["empresa", "raiz", "razao_anp", "vinculo"])
    m = pd.read_csv(caminho, dtype=str)
    m.columns = ["empresa", "raiz", "razao_anp", "vinculo"]
    m["raiz"] = m["raiz"].str.replace(r"\D", "", regex=True).str.zfill(8)
    m["empresa"] = m["empresa"].str.strip()
    return m.drop_duplicates("raiz", keep="first")


@st.cache_data(show_spinner=False)
def carregar_grupos(caminho):
    if caminho is None:
        return dict(GRUPO_PADRAO)
    g = pd.read_csv(caminho, dtype=str).dropna()
    g.columns = ["grupo", "empresa"][: len(g.columns)]
    out = {}
    for nome, sub in g.groupby("grupo", sort=False):
        out[nome.strip()] = [e.strip() for e in sub["empresa"]]
    return out or dict(GRUPO_PADRAO)


try:
    arq_anp, arq_valor, arq_mapa, arq_grupos = localizar_arquivos()
    anp = carregar_anp(arq_anp)
    valor, info = carregar_valor(arq_valor)
    mapa = carregar_mapa(arq_mapa)
    grupos_salvos = carregar_grupos(arq_grupos)
except Exception as e:
    st.error(f"Não consegui ler os dados: {e}.\n\nConfira se os arquivos da ANP (`Etanol_Capacidade_*.csv`), a "
             "planilha do Valor 1000 (`.xlsx`) e `mapa_empresas.csv` estão no repositório.")
    st.stop()

FONTE_VALOR = f"Valor 1000, edição {info['edicao']}"
nome_raiz = anp.sort_values("data").groupby("raiz")["razao"].last()
nome_raiz = nome_raiz.str.replace(r"\s*-?\s*EM RECUPERA[ÇC][ÃA]O JUDICIAL", " (RJ)", regex=True, case=False).str.strip()
anp["empresa"] = anp["raiz"].map(dict(zip(mapa["raiz"], mapa["empresa"]))).fillna(anp["raiz"].map(nome_raiz))
MESES = [pd.Timestamp(m) for m in sorted(anp["data"].unique())]

# ---------------------------------------------------------------------------
# Barra lateral
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown("### Período e setor")
    mes_ref = st.selectbox("Mês de referência (ANP)", MESES[::-1], format_func=mes_txt, index=0)
    opcoes_comp = [m for m in MESES if m < mes_ref][::-1]
    idx12 = next((i for i, m in enumerate(opcoes_comp) if m <= mes_ref - pd.DateOffset(months=12)), 0)
    mes_comp = st.selectbox("Comparar com", opcoes_comp, format_func=mes_txt, index=idx12) if opcoes_comp else None
    med = st.radio("Medida de capacidade", list(MEDIDAS), format_func=MEDIDAS.get, horizontal=False,
                   help="A ANP autoriza separadamente anidro e hidratado; a soma é a capacidade autorizada total, "
                        "não a produção simultânea possível.")
    setores = sorted(valor["setor"].dropna().unique())
    setor_sel = st.multiselect("Setor de referência (Valor 1000)", setores,
                               default=["Bioenergia"] if "Bioenergia" in setores else setores[:1])

cap_ref = anp[anp["data"] == mes_ref]
cap_comp = anp[anp["data"] == mes_comp] if mes_comp is not None else anp.iloc[0:0]
universo = sorted(set(valor["empresa"]) | set(anp.loc[anp["data"] >= MESES[max(0, len(MESES) - 24)], "empresa"]),
                  key=str.lower)

with st.sidebar:
    st.markdown("---")
    st.markdown("### Usinas monitoradas")
    if "grupos_sessao" not in st.session_state:
        st.session_state.grupos_sessao = {k: list(v) for k, v in grupos_salvos.items()}
    grupos = st.session_state.grupos_sessao
    if "_proximo_grupo" in st.session_state:
        st.session_state.grupo_escolhido = st.session_state.pop("_proximo_grupo")
    escolha = st.selectbox("Grupo de monitoramento", list(grupos) + [NOVO], key="grupo_escolhido")
    if escolha == NOVO:
        nome_grupo = st.text_input("Nome do novo grupo", value="Novo grupo", key="nome_novo")
        membros_ini = []
    else:
        nome_grupo = escolha
        membros_ini = [e for e in grupos[escolha] if e in universo]
    monitoradas = st.multiselect("Usinas do grupo", universo, default=membros_ini, key=f"membros_{escolha}",
                                 help="Todas as empresas do Valor 1000 e todas as empresas com capacidade na ANP. "
                                      "Usinas só da ANP aparecem apenas nos dados de capacidade.")
    ausentes = [e for e in (grupos.get(escolha, []) if escolha != NOVO else []) if e not in universo]
    if ausentes:
        st.caption("Não encontradas nos dados: " + ", ".join(ausentes))
    c1, c2 = st.columns(2)
    if c1.button("Salvar no app", width="stretch", disabled=not monitoradas or not nome_grupo.strip()):
        grupos[nome_grupo.strip()] = list(monitoradas)
        st.session_state._proximo_grupo = nome_grupo.strip()
        st.rerun()
    if c2.button("Excluir grupo", width="stretch", disabled=escolha == NOVO or len(grupos) <= 1):
        grupos.pop(escolha, None)
        st.session_state._proximo_grupo = next(iter(grupos))
        st.rerun()
    st.download_button("Baixar grupos (CSV)",
                       pd.DataFrame([{"Grupo": g, "Empresa": e} for g, es in grupos.items() for e in es])
                       .to_csv(index=False).encode("utf-8-sig"), "grupos_monitoramento.csv", "text/csv", width="stretch")
    st.caption("“Salvar no app” vale até fechar a página. Para manter o grupo, baixe o CSV e substitua "
               "`grupos_monitoramento.csv` no GitHub.")
    st.markdown("---")
    COMPACTO = st.toggle("Modo celular (tabelas e gráficos enxutos)", value=COMPACTO)

mon = set(monitoradas)


# ---------------------------------------------------------------------------
# Indicadores por empresa
# ---------------------------------------------------------------------------
def por_empresa(d):
    g = d.groupby("empresa").agg(cap=(med, "sum"), anidro=("anidro", "sum"), hidratado=("hidratado", "sum"),
                                 plantas=("cnpj", "nunique"), ufs=("uf", lambda x: ", ".join(sorted(set(x)))))
    return g[g["cap"] > 0].sort_values("cap", ascending=False)


emp_ref, emp_comp = por_empresa(cap_ref), por_empresa(cap_comp)
total_ref, total_comp = cap_ref[med].sum(), cap_comp[med].sum()

ind = valor.set_index("empresa").reindex(sorted(set(valor["empresa"]) | set(emp_ref.index) | mon))
ind["no_setor"] = ind["setor"].isin(setor_sel)
ind["cap"] = emp_ref["cap"].reindex(ind.index)
ind["cap_ant"] = emp_comp["cap"].reindex(ind.index)
ind["var_cap"] = ((ind["cap"] / ind["cap_ant"] - 1) * 100).where(ind["cap_ant"] > 0)
ind["part"] = ind["cap"] / total_ref if total_ref else np.nan
ind["plantas"] = emp_ref["plantas"].reindex(ind.index)
ind["rec_cap"] = (ind["receita"] * 1000 / ind["cap"]).where(ind["cap"] > 0)
setor = ind[ind["no_setor"]]
rec_tot = setor["receita"].sum()

# Métricas dos rankings: chave -> (nome, unidade, formatador, base)
#   base "valor": empresas do setor no Valor 1000 · "anp": todas as empresas com capacidade · "ambas": as duas
METRICAS = {
    "receita": ("Receita líquida", "R$ milhões", lambda v: num_br(v, 1), "valor"),
    "lucro": ("Lucro líquido", "R$ milhões", lambda v: num_br(v, 1), "valor"),
    "margem": ("Margem líquida", "%", lambda v: pct(v), "valor"),
    "cap": ("Capacidade autorizada", "m³/d", lambda v: num_br(v), "anp"),
    "var_receita": ("Variação da receita", "%", lambda v: pct(v, fracao=False), "valor"),
    "var_lucro": ("Variação do lucro", "%", lambda v: pct(v, fracao=False), "valor"),
    "var_cap": (f"Variação da capacidade vs {mes_txt(mes_comp) if mes_comp is not None else '—'}", "%",
                lambda v: pct(v, fracao=False), "anp"),
    "rec_cap": ("Receita por capacidade", "R$ mil por m³/d", lambda v: num_br(v, 1), "ambas"),
}


def valor_titulo(k, v):
    """Valor com unidade, para os títulos das figuras."""
    if k in ("receita", "lucro"):
        return mm(v)
    if k == "cap":
        return f"{num_br(v)} m³/d"
    if k == "rec_cap":
        return f"R$ {num_br(v, 1)} mil por m³/d"
    return METRICAS[k][2](v)


def base_metrica(k):
    b = METRICAS[k][3]
    if b == "anp":
        return ind.loc[ind["cap"].notna(), k].dropna()
    return ind.loc[ind["no_setor"], k].dropna()


# ---------------------------------------------------------------------------
# Componentes visuais
# ---------------------------------------------------------------------------
class Numeracao:
    def __init__(self):
        self.n = 0

    def __call__(self):
        self.n += 1
        return self.n


figura = Numeracao()
tabela_n = Numeracao()


def estilo(fig, altura=380, legenda=True):
    if COMPACTO:
        altura = max(260, int(altura * 0.78))
    fig.update_layout(
        template="simple_white", height=altura, separators=",.",
        margin=dict(l=4, r=8, t=10, b=4) if COMPACTO else dict(l=8, r=16, t=10, b=8),
        font=dict(family="Schibsted Grotesk, Segoe UI, sans-serif", size=11 if COMPACTO else 13, color=INK),
        dragmode=False, paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", showlegend=legenda,
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0, title=None),
        hoverlabel=dict(bgcolor="white", font_size=13),
    )
    fig.update_xaxes(showgrid=False, linecolor=LINE, tickfont=dict(color=MUTED), fixedrange=True)
    fig.update_yaxes(showgrid=True, gridcolor="#EEF0F2", linecolor=LINE, tickfont=dict(color=MUTED), fixedrange=True)
    return fig


def mostrar(fig, dados: pd.DataFrame | None, nome: str):
    """Gráfico com botão de imagem e, abaixo, os dados em Excel."""
    cfg = {"displaylogo": False, "modeBarButtons": [["toImage"]],
           "toImageButtonOptions": {"format": "png", "filename": f"usinas_{nome}", "scale": 2}}
    st.plotly_chart(fig, width="stretch", config=cfg, key=f"g_{nome}")
    if dados is not None and len(dados):
        buf = io.BytesIO()
        dados.to_excel(buf, index=False, sheet_name="dados")
        st.download_button("Baixar dados (Excel)", buf.getvalue(), file_name=f"usinas_{nome}.xlsx", key=f"dl_{nome}",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def legenda_fig(titulo, sub=""):
    st.markdown(f'<div class="fig">Figura {figura()}</div><div class="figt">{titulo}</div>'
                + (f'<div class="figs">{sub}</div>' if sub else ""), unsafe_allow_html=True)


def legenda_tab(titulo, sub=""):
    st.markdown(f'<div class="fig">Tabela {tabela_n()}</div><div class="figt">{titulo}</div>'
                + (f'<div class="figs">{sub}</div>' if sub else ""), unsafe_allow_html=True)


def fonte(txt):
    st.markdown(f'<div class="src">Fonte: {txt}</div>', unsafe_allow_html=True)


def nota(txt):
    st.markdown(f'<p class="note">{txt}</p>', unsafe_allow_html=True)


def destaque_monitoradas(df, col="Empresa"):
    return df.style.apply(lambda r: ["font-weight: 700; background-color: #EEF3FA" if r[col] in mon else "" for _ in r],
                          axis=1)


def tabela(df, altura=None, **kw):
    n = len(df.data) if hasattr(df, "data") else len(df)       # aceita DataFrame ou Styler
    st.dataframe(df, hide_index=True, width="stretch", height=altura or min(38 + 35 * n, 640), **kw)


def rotulos_sem_sobreposicao(px, py, textos, largura, altura):
    """Deslocamento (pixels) de cada rótulo evitando pontos e outros rótulos."""
    cand = [(0, -14), (0, 14), (26, -10), (-26, -10), (26, 10), (-26, 10), (42, 0), (-42, 0),
            (0, -28), (0, 28), (42, -22), (-42, -22), (42, 22), (-42, 22)]
    caixas, saida = [], []
    for cx, cy, t in zip(px, py, textos):
        if not t:
            saida.append((0, 0))
            continue
        w, h = 6.6 * len(t) + 6, 15
        melhor, custo_min = cand[0], 1e18
        for ox, oy in cand:
            b = (cx + ox - w / 2, cy + oy - h / 2, cx + ox + w / 2, cy + oy + h / 2)
            custo = (abs(ox) + abs(oy)) * 0.05
            custo += sum(1000 for qx, qy in zip(px, py) if b[0] - 7 < qx < b[2] + 7 and b[1] - 7 < qy < b[3] + 7)
            custo += sum(max(0, min(b[2], c[2]) - max(b[0], c[0])) * max(0, min(b[3], c[3]) - max(b[1], c[1])) * 4
                         for c in caixas)
            if b[0] < 0 or b[2] > largura or b[1] < 0 or b[3] > altura:
                custo += 300
            if custo < custo_min:
                melhor, custo_min = (ox, oy), custo
        caixas.append((cx + melhor[0] - w / 2, cy + melhor[1] - h / 2, cx + melhor[0] + w / 2, cy + melhor[1] + h / 2))
        saida.append(melhor)
    return saida


def ticks_log(lo, hi):
    dec = np.log10(hi) - np.log10(lo)
    mult = (1, 2, 5) if dec <= 2.2 else (1, 3) if dec <= 3.5 else (1,)
    vals = [m * 10 ** e for e in range(int(np.floor(np.log10(lo))), int(np.ceil(np.log10(hi))) + 1) for m in mult]
    vals = [v for v in vals if lo <= v <= hi]
    return dict(type="log", tickvals=vals, ticktext=[num_br(v) for v in vals])


def barras_ranking(serie: pd.Series, fmt_fn, altura=None, nome="ranking", unidade=""):
    """Barras horizontais de um ranking; usinas monitoradas no azul de destaque."""
    s = serie.iloc[::-1]
    cores = [DESTAQUE if e in mon else (NEGATIVO if v < 0 else MID) for e, v in s.items()]
    fig = go.Figure(go.Bar(x=s.values, y=list(s.index), orientation="h", marker_color=cores,
                           text=[fmt_fn(v) for v in s.values], textposition="outside", cliponaxis=False,
                           hovertemplate="%{y}: %{text}" + (f" {unidade}" if unidade else "") + "<extra></extra>"))
    lo, hi = min(0, s.min()), max(0, s.max())
    pad = (hi - lo) * 0.22 or 1
    fig.update_xaxes(showticklabels=False, range=[lo - (pad if lo < 0 else 0), hi + pad], zeroline=True,
                     zerolinecolor=LINE)
    fig.update_yaxes(showgrid=False, ticktext=[f"<b>{e}</b>" if e in mon else e for e in s.index],
                     tickvals=list(s.index))
    return estilo(fig, altura or max(220, 50 + 30 * len(s)), legenda=False)


# ---------------------------------------------------------------------------
# Capa, indicadores e parágrafo de abertura
# ---------------------------------------------------------------------------
st.markdown(
    '<div class="capa"><div class="kick"><b>Bioenergia</b><span>|</span><span>Monitoramento Usinas</span></div>'
    '<div class="tg-t">Monitoramento Usinas</div>'
    '<p class="tg-d">Capacidade autorizada de etanol, segundo a ANP, e os resultados das maiores empresas de '
    'bioenergia, segundo o Valor 1000, com um grupo de usinas em acompanhamento.</p>'
    f'<div class="tg-m">ANP: {cap_ref["cnpj"].nunique()} plantas em {mes_txt(mes_ref)} · Valor 1000 {info["edicao"]}: '
    f'{len(setor)} empresas de {", ".join(setor_sel)} · grupo “{nome_grupo}”: {len(monitoradas)} usinas</div></div>',
    unsafe_allow_html=True)

share = emp_ref["cap"] / total_ref if total_ref else pd.Series(dtype=float)
cr10 = share.head(10).sum()
part_mon_cap = emp_ref[emp_ref.index.isin(mon)]["cap"].sum() / total_ref if total_ref else np.nan
rec_mon = ind.loc[ind.index.isin(mon), "receita"].sum()
n_prej = int((setor["lucro"] < 0).sum())
kpis = [
    ("Capacidade autorizada", f"{num_br(total_ref / 1000, 1)} mil m³/d",
     f"{var_pct(total_ref, total_comp)} vs {mes_txt(mes_comp)}" if mes_comp is not None else MEDIDAS[med]),
    ("Plantas autorizadas", num_br(cap_ref["cnpj"].nunique()), f"{len(emp_ref)} empresas"),
    ("Receita do setor", mm(rec_tot), f"{len(setor)} empresas, exercício {info['ano_atual']}"),
    ("Margem líquida mediana", pct(setor["margem"].median()), f"{n_prej} empresas com prejuízo"),
    ("10 maiores em capacidade", pct(cr10, 0), "da capacidade autorizada"),
    ("Usinas monitoradas", pct(part_mon_cap), f"da capacidade · {pct(rec_mon / rec_tot) if rec_tot else '—'} da receita"),
]
st.markdown('<div class="kpis">' + "".join(f'<div class="kpi"><div class="l">{l}</div><div class="v">{v}</div>'
                                           f'<div class="n">{n}</div></div>' for l, v, n in kpis) + "</div>",
            unsafe_allow_html=True)

frases = []
if len(setor):
    lider_r = setor["receita"].idxmax()
    frases.append(f"As {len(setor)} empresas de {', '.join(setor_sel).lower()} do Valor 1000 somam {mm(rec_tot)} de receita "
                  f"no exercício de {info['ano_atual']}; {lider_r} lidera, com {pct(setor.at[lider_r, 'receita'] / rec_tot)} do total.")
if len(emp_ref):
    frases.append(f"A capacidade autorizada de etanol é de {num_br(total_ref)} m³/d em {mes_txt(mes_ref)}"
                  + (f" ({var_pct(total_ref, total_comp)} em relação a {mes_txt(mes_comp)})" if mes_comp is not None else "")
                  + f", e as 10 maiores empresas detêm {pct(cr10, 0)}; {emp_ref.index[0]} é a maior, com {pct(share.iloc[0])}.")
if len(setor):
    frases.append(f"A margem líquida mediana do setor é de {pct(setor['margem'].median())}, e {n_prej} empresas registraram prejuízo.")
if monitoradas:
    frases.append(f"As {len(monitoradas)} usinas do grupo “{nome_grupo}” respondem por {pct(part_mon_cap)} da capacidade"
                  + (f" e por {pct(rec_mon / rec_tot)} da receita do setor." if rec_tot else "."))
st.markdown(f'<p class="lead">{" ".join(frases)}</p>', unsafe_allow_html=True)

aba_geral, aba_rank, aba_cap, aba_mon, aba_valor = st.tabs(
    ["Visão geral", "Maiores empresas", "Capacidade (ANP)", "Usinas monitoradas", "Setor no Valor 1000"])

# ---------------------------------------------------------------------------
# Visão geral
# ---------------------------------------------------------------------------
with aba_geral:
    # ---------------- Figura: capacidade autorizada × receita, com a linha de receita por capacidade ----------------
    d = ind[["cap", "receita", "no_setor"]].dropna(subset=["cap", "receita"])
    d = d[(d["no_setor"] | d.index.isin(mon)) & (d["cap"] > 0) & (d["receita"] > 0)]
    if len(d) >= 2:
        ref = d[d["no_setor"]]
        mx, my = ref["cap"].median(), ref["receita"].median()
        rc_med = (ref["receita"] * 1000 / ref["cap"]).median()          # R$ mil por m³/d
        dm = d[d.index.isin(mon)]
        acima_linha = int((dm["receita"] * 1000 / dm["cap"] > rc_med).sum())
        legenda_fig(f"{acima_linha} das {len(dm)} usinas monitoradas geram mais receita por m³/d do que a mediana do setor"
                    if len(dm) else "Capacidade autorizada e receita das empresas do setor",
                    f"Capacidade autorizada ({MEDIDAS[med].lower()}, m³/d) e receita líquida (R$ milhões), escalas logarítmicas. "
                    f"Linha contínua: receita por capacidade mediana do setor (R$ {num_br(rc_med, 0)} mil por m³/d); "
                    f"acima dela, mais receita para o mesmo parque. Tracejado: medianas")
        lx, hx = d["cap"].min() / 1.6, d["cap"].max() * 1.6
        ly, hy = d["receita"].min() / 1.6, d["receita"].max() * 1.6
        fig = go.Figure()
        fig.add_vline(x=mx, line=dict(color="#C9CDD2", width=1, dash="dash"))
        fig.add_hline(y=my, line=dict(color="#C9CDD2", width=1, dash="dash"))
        gx = np.geomspace(lx, hx, 60)
        gy = rc_med * gx / 1000
        ok = (gy >= ly) & (gy <= hy)
        fig.add_scatter(x=gx[ok], y=gy[ok], mode="lines", line=dict(color=INK, width=1.4), name="Receita por capacidade mediana",
                        hoverinfo="skip")
        if ok.any():
            fig.add_annotation(x=np.log10(gx[ok][-1]), y=np.log10(gy[ok][-1]), text=f"R$ {num_br(rc_med, 0)} mil por m³/d",
                               showarrow=False, xanchor="right", yanchor="bottom", yshift=4, font=dict(size=11.5, color=INK))
        for grupo_, cor_, tam_, nome_ in ((~d.index.isin(mon), MID, 9, "Setor"),
                                         (d.index.isin(mon), DESTAQUE, 13, "Usinas monitoradas")):
            sub = d[grupo_]
            if len(sub):
                fig.add_scatter(x=sub["cap"], y=sub["receita"], mode="markers", name=nome_,
                                marker=dict(size=tam_, color=cor_, opacity=0.9, line=dict(color="white", width=1)),
                                customdata=[[e, num_br(r_["cap"]), num_br(r_["receita"], 1),
                                             num_br(r_["receita"] * 1000 / r_["cap"], 0)] for e, r_ in sub.iterrows()],
                                hovertemplate="<b>%{customdata[0]}</b><br>%{customdata[1]} m³/d<br>R$ %{customdata[2]} mi"
                                              "<br>R$ %{customdata[3]} mil por m³/d<extra></extra>")
        W, H = 1000, 420
        tx = lambda v: (np.log10(v) - np.log10(lx)) / (np.log10(hx) - np.log10(lx)) * W
        ty = lambda v: H - (np.log10(v) - np.log10(ly)) / (np.log10(hy) - np.log10(ly)) * H
        rot = list(dm.index) + [e for e in d.index if e not in mon]
        for e, (ox, oy) in zip(rot, rotulos_sem_sobreposicao([tx(d.at[e, "cap"]) for e in rot],
                                                            [ty(d.at[e, "receita"]) for e in rot],
                                                            [e if e in mon else "" for e in rot], W, H)):
            if e in mon:
                fig.add_annotation(x=np.log10(d.at[e, "cap"]), y=np.log10(d.at[e, "receita"]), text=e, ax=ox, ay=oy,
                                   showarrow=True, arrowhead=0, arrowwidth=0.6, standoff=7,
                                   arrowcolor=MUTED if (abs(ox) > 25 or abs(oy) > 20) else "rgba(0,0,0,0)",
                                   font=dict(size=12, color=DESTAQUE))
        fig.update_xaxes(title="Capacidade autorizada (m³/d)", range=[np.log10(lx), np.log10(hx)], showgrid=True,
                         gridcolor="#EEF0F2", **ticks_log(lx, hx))
        fig.update_yaxes(title="Receita líquida (R$ milhões)", range=[np.log10(ly), np.log10(hy)], **ticks_log(ly, hy))
        dados = d.assign(rc=d["receita"] * 1000 / d["cap"]).reset_index().rename(columns={
            "index": "Empresa", "empresa": "Empresa", "cap": "Capacidade (m³/d)", "receita": "Receita (R$ mi)",
            "rc": "Receita por capacidade (R$ mil por m³/d)", "no_setor": "No setor"})
        mostrar(estilo(fig, 540), dados, "capacidade_receita")
        fonte(f"{FONTE_VALOR}; {FONTE_ANP}, {mes_txt(mes_ref)}. A capacidade da ANP é só de etanol: usinas com mix "
              "voltado ao açúcar tendem a ficar acima da linha.")

    # ---------------- Tabela: comparativo das usinas monitoradas ----------------
    if monitoradas:
        legenda_tab("Indicadores e capacidade produtiva das usinas monitoradas",
                    f"Grupo “{nome_grupo}” · Valor 1000 {info['edicao']} (exercício {info['ano_atual']}) e ANP "
                    f"({mes_txt(mes_ref)}) · última coluna: mediana do setor")
        p = ind.reindex([e for e in monitoradas if e in ind.index])
        mix = emp_ref[["anidro", "hidratado"]].reindex(p.index)
        setor_cap = ind[ind["cap"].notna()]
        linhas = [
            ("Receita líquida (R$ mi)", p["receita"], lambda v: num_br(v, 1), setor["receita"].median()),
            ("Variação da receita", p["var_receita"], lambda v: pct(v, fracao=False), setor["var_receita"].median()),
            ("Lucro líquido (R$ mi)", p["lucro"], lambda v: num_br(v, 1), setor["lucro"].median()),
            ("Variação do lucro", p["var_lucro"], lambda v: pct(v, fracao=False), setor["var_lucro"].median()),
            ("Margem líquida", p["margem"], pct, setor["margem"].median()),
            (f"Posição no Valor 1000 ({info['ano_atual']})", p["class_atual"], lambda v: f"{num_br(v)}º", None),
            (f"Capacidade autorizada – {MEDIDAS[med].lower()} (m³/d)", p["cap"], num_br, setor_cap["cap"].median()),
            ("Capacidade de anidro (m³/d)", mix["anidro"], num_br, emp_ref["anidro"].median()),
            ("Capacidade de hidratado (m³/d)", mix["hidratado"], num_br, emp_ref["hidratado"].median()),
            (f"Variação da capacidade vs {mes_txt(mes_comp) if mes_comp is not None else '—'}", p["var_cap"],
             lambda v: pct(v, fracao=False), setor_cap["var_cap"].median()),
            ("Participação na capacidade do setor", p["part"], lambda v: pct(v, 2), setor_cap["part"].median()),
            ("Plantas autorizadas", p["plantas"], num_br, emp_ref["plantas"].median()),
            ("% anidro na capacidade", mix["anidro"] / (mix["anidro"] + mix["hidratado"]), pct,
             (emp_ref["anidro"] / (emp_ref["anidro"] + emp_ref["hidratado"])).median()),
            ("Receita por capacidade (R$ mil por m³/d)", p["rec_cap"], lambda v: num_br(v, 0), setor["rec_cap"].median()),
        ]
        comp = pd.DataFrame([{"Indicador": nome_, **{e: fn(serie_.get(e, np.nan)) for e in p.index},
                              "Mediana do setor": fn(medv) if medv is not None else "—"}
                             for nome_, serie_, fn, medv in linhas])
        st.dataframe(comp.style.set_properties(subset=["Mediana do setor"],
                                               **{"background-color": "#F2F3F5", "font-style": "italic"}),
                     hide_index=True, width="stretch", height=38 + 35 * len(comp),
                     column_config={"Indicador": st.column_config.TextColumn(width="medium")})
        buf = io.BytesIO()
        comp.to_excel(buf, index=False, sheet_name="dados")
        st.download_button("Baixar tabela (Excel)", buf.getvalue(), file_name="usinas_comparativo_monitoradas.xlsx",
                           key="dl_comp_mon", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.markdown('<div class="sumline">Medianas: indicadores financeiros entre as empresas do setor no Valor 1000; '
                    'capacidade, plantas e % anidro entre todas as empresas com capacidade na ANP.</div>',
                    unsafe_allow_html=True)
        fonte(f"{FONTE_VALOR}; {FONTE_ANP}.")

    # ---------------- Figura: dispersão das monitoradas por receita, lucro e margem ----------------
    dd = ind[["receita", "lucro", "margem", "no_setor"]].dropna(subset=["receita", "margem"])
    dd = dd[(dd["no_setor"] | dd.index.isin(mon)) & (dd["receita"] > 0)]
    dmon = dd[dd.index.isin(mon)]
    if len(dmon):
        ref = dd[dd["no_setor"]]
        mr, mmg = ref["receita"].median(), ref["margem"].median()
        n_acima = int((dmon["margem"] > mmg).sum())
        n_prej = int((dmon["lucro"] < 0).sum())
        legenda_fig(f"{n_acima} das {len(dmon)} usinas monitoradas têm margem acima da mediana do setor"
                    + (f"; {n_prej} registraram prejuízo" if n_prej else ""),
                    f"Receita líquida (R$ milhões, escala logarítmica) e margem líquida, exercício {info['ano_atual']}. "
                    "Tamanho do círculo: lucro ou prejuízo em valor absoluto; círculo vazado vermelho: prejuízo. "
                    "Tracejado: medianas do setor")
        lx, hx = dd["receita"].min() / 1.5, dd["receita"].max() * 1.5
        my0, my1 = dd["margem"].min(), dd["margem"].max()
        pad = (my1 - my0) * 0.12 or 0.02
        ly, hy = my0 - pad, my1 + pad
        lmax = dd["lucro"].abs().max() or 1
        tam = lambda v: 10 + 34 * (abs(v) / lmax) ** 0.5 if pd.notna(v) else 10
        fig = go.Figure()
        fig.add_vline(x=mr, line=dict(color="#C9CDD2", width=1, dash="dash"))
        fig.add_hline(y=mmg, line=dict(color="#C9CDD2", width=1, dash="dash"))
        fig.add_hline(y=0, line=dict(color=MUTED, width=1))
        sset = dd[~dd.index.isin(mon)]
        if len(sset):
            fig.add_scatter(x=sset["receita"], y=sset["margem"], mode="markers", name="Setor",
                            marker=dict(size=[tam(v) for v in sset["lucro"]], color="rgba(181,185,191,0.45)",
                                        line=dict(color="white", width=1)),
                            customdata=[[e, num_br(r_["receita"], 1), num_br(r_["lucro"], 1), pct(r_["margem"])]
                                        for e, r_ in sset.iterrows()],
                            hovertemplate="<b>%{customdata[0]}</b><br>Receita: R$ %{customdata[1]} mi<br>Lucro: R$ "
                                          "%{customdata[2]} mi<br>Margem: %{customdata[3]}<extra></extra>")
        for nome_, sub, preench in (("Usinas monitoradas – lucro", dmon[dmon["lucro"] >= 0], True),
                                    ("Usinas monitoradas – prejuízo", dmon[dmon["lucro"] < 0], False)):
            if len(sub):
                fig.add_scatter(x=sub["receita"], y=sub["margem"], mode="markers", name=nome_,
                                marker=dict(size=[tam(v) for v in sub["lucro"]],
                                            color=DESTAQUE if preench else "rgba(255,255,255,0.6)",
                                            line=dict(color="white" if preench else NEGATIVO, width=1 if preench else 2)),
                                customdata=[[e, num_br(r_["receita"], 1), num_br(r_["lucro"], 1), pct(r_["margem"])]
                                            for e, r_ in sub.iterrows()],
                                hovertemplate="<b>%{customdata[0]}</b><br>Receita: R$ %{customdata[1]} mi<br>Lucro: R$ "
                                              "%{customdata[2]} mi<br>Margem: %{customdata[3]}<extra></extra>")
        W, H = 1000, 420
        tx = lambda v: (np.log10(v) - np.log10(lx)) / (np.log10(hx) - np.log10(lx)) * W
        ty = lambda v: H - (v - ly) / (hy - ly) * H
        rot = list(dmon.index) + [e for e in dd.index if e not in mon]
        rotulo_txt = {e: f"{e} ({mm(dd.at[e, 'lucro'])})" for e in dmon.index}
        for e, (ox, oy) in zip(rot, rotulos_sem_sobreposicao([tx(dd.at[e, "receita"]) for e in rot],
                                                            [ty(dd.at[e, "margem"]) for e in rot],
                                                            [rotulo_txt.get(e, "") for e in rot], W, H)):
            if e in mon:
                fig.add_annotation(x=np.log10(dd.at[e, "receita"]), y=dd.at[e, "margem"],
                                   text=rotulo_txt[e], ax=ox, ay=oy, showarrow=True,
                                   arrowhead=0, arrowwidth=0.6, standoff=9, arrowcolor=MUTED,
                                   font=dict(size=11.5, color=DESTAQUE if dd.at[e, "lucro"] >= 0 else NEGATIVO))
        fig.update_xaxes(title="Receita líquida (R$ milhões)", range=[np.log10(lx), np.log10(hx)], showgrid=True,
                         gridcolor="#EEF0F2", **ticks_log(lx, hx))
        fig.update_yaxes(title="Margem líquida", range=[ly, hy], tickformat=".0%")
        dados = dd.reset_index().rename(columns={"index": "Empresa", "empresa": "Empresa", "receita": "Receita (R$ mi)",
                                                 "lucro": "Lucro (R$ mi)", "margem": "Margem", "no_setor": "No setor"})
        dados["Monitorada"] = dados["Empresa"].isin(mon)
        mostrar(estilo(fig, 560), dados, "monitoradas_receita_lucro_margem")
        fonte(FONTE_VALOR + ".")

    # ---------------- Maiores em capacidade e em lucro ----------------
    c1, c2 = st.columns(2, gap="large")
    with c1:
        top_c = emp_ref["cap"].head(10)
        if len(top_c):
            legenda_fig(f"As 10 maiores detêm {pct(cr10, 0)} da capacidade autorizada",
                        f"Capacidade autorizada ({MEDIDAS[med].lower()}), m³/d, {mes_txt(mes_ref)}")
            mostrar(barras_ranking(top_c, lambda v: num_br(v), 380, unidade="m³/d"),
                    top_c.rename("Capacidade (m³/d)").reset_index().rename(columns={"empresa": "Empresa"}), "top_capacidade")
            fonte(FONTE_ANP + ".")
    with c2:
        top_l = setor["lucro"].dropna().sort_values(ascending=False).head(10)
        if len(top_l):
            legenda_fig(f"{top_l.index[0]} tem o maior lucro: {mm(top_l.iloc[0])}",
                        f"Lucro líquido, R$ milhões, exercício {info['ano_atual']}")
            mostrar(barras_ranking(top_l, lambda v: num_br(v, 0), 380, unidade="R$ mi"),
                    top_l.rename("Lucro (R$ mi)").reset_index().rename(columns={"empresa": "Empresa"}), "top_lucro")
            fonte(FONTE_VALOR + ".")

# ---------------------------------------------------------------------------
# Maiores empresas (rankings configuráveis)
# ---------------------------------------------------------------------------
with aba_rank:
    nota("Escolha o indicador e o tamanho do ranking. Indicadores financeiros comparam as empresas do setor no Valor "
         "1000; capacidade compara todas as empresas com capacidade autorizada na ANP. Usinas monitoradas em azul.")
    c1, c2, c3 = st.columns([2, 1, 1])
    k = c1.selectbox("Indicador", list(METRICAS), format_func=lambda x: METRICAS[x][0], key="rk_k")
    n_rank = c2.select_slider("Tamanho", options=[10, 15, 20, 30, 50], value=10 if COMPACTO else 15, key="rk_n")
    ordem = c3.radio("Ordem", ["Maiores", "Menores"], horizontal=True, key="rk_o")
    nome_k, un_k, fmt_k, _ = METRICAS[k]
    base = base_metrica(k)
    if base.empty:
        st.info("Sem dados para esse indicador.")
    else:
        rk = base.sort_values(ascending=(ordem == "Menores")).head(n_rank)
        n_mon = int(rk.index.isin(mon).sum())
        legenda_fig(f"{rk.index[0]} {'lidera' if ordem == 'Maiores' else 'tem o menor valor'} em {nome_k.lower()}: "
                    f"{valor_titulo(k, rk.iloc[0])}" + (f" · {n_mon} usina(s) monitorada(s) entre as {len(rk)}" if n_mon else ""),
                    f"{ordem} {len(rk)} de {len(base)} empresas · {nome_k} ({un_k})")
        mostrar(barras_ranking(rk, fmt_k, unidade=un_k if un_k != "%" else ""),
                rk.rename(f"{nome_k} ({un_k})").reset_index().rename(columns={"index": "Empresa", "empresa": "Empresa"}),
                f"ranking_{k}")
        fonte(FONTE_VALOR + "." if METRICAS[k][3] == "valor" else f"{FONTE_ANP}, {mes_txt(mes_ref)}." if METRICAS[k][3] == "anp"
              else f"{FONTE_VALOR}; {FONTE_ANP}.")

        legenda_tab(f"Ranking por {nome_k.lower()}", f"{ordem} {len(rk)} · demais indicadores para comparação")
        r_ = ind.reindex(rk.index)
        t = pd.DataFrame({
            "#": range(1, len(rk) + 1), "Empresa": rk.index, f"{nome_k} ({un_k})": [fmt_k(v) for v in rk.values],
            "Receita (R$ mi)": [num_br(v, 1) for v in r_["receita"]], "Lucro (R$ mi)": [num_br(v, 1) for v in r_["lucro"]],
            "Margem": [pct(v) for v in r_["margem"]], "Var. receita": [pct(v, fracao=False) for v in r_["var_receita"]],
            "Capacidade (m³/d)": [num_br(v) for v in r_["cap"]], "Part. capacidade": [pct(v) for v in r_["part"]],
            f"Rank Valor {info['ano_atual']}": [num_br(v) for v in r_["class_atual"]],
        })
        repetida = {"receita": "Receita (R$ mi)", "lucro": "Lucro (R$ mi)", "margem": "Margem",
                    "var_receita": "Var. receita", "cap": "Capacidade (m³/d)"}.get(k)
        if repetida:
            t = t.drop(columns=[repetida])
        if COMPACTO:
            t = t[["#", "Empresa", f"{nome_k} ({un_k})"]]
        tabela(destaque_monitoradas(t))
        fonte(f"{FONTE_VALOR}; {FONTE_ANP}, {mes_txt(mes_ref)}.")


# ---------------------------------------------------------------------------
# Capacidade (ANP)
# ---------------------------------------------------------------------------
with aba_cap:
    c1, c2 = st.columns([3, 1])
    n_top = c2.selectbox("Linhas", [15, 30, 50, "Todas"], index=0, key="t1_n")
    top = emp_ref if n_top == "Todas" else emp_ref.head(int(n_top))
    with c1:
        legenda_tab("Maiores empresas por capacidade autorizada",
                    f"{MEDIDAS[med]}, m³/d, {mes_txt(mes_ref)} · usinas monitoradas em destaque")
    t1 = pd.DataFrame({
        "#": [int(emp_ref.index.get_loc(e)) + 1 for e in top.index], "Empresa": top.index,
        "Capacidade (m³/d)": [num_br(v) for v in top["cap"]], "Part. setor": [pct(v) for v in share.reindex(top.index)],
        "Part. acumulada": [pct(v) for v in share.cumsum().reindex(top.index)],
        f"Var. vs {mes_txt(mes_comp) if mes_comp is not None else '—'}": [var_pct(v, emp_comp["cap"].get(e, np.nan))
                                                                           for e, v in top["cap"].items()],
        "% anidro": [pct(a / (a + h)) if (a + h) else "—" for a, h in zip(top["anidro"], top["hidratado"])],
        "Plantas": top["plantas"].values, "UFs": top["ufs"].values,
    })
    if COMPACTO:
        t1 = t1[["#", "Empresa", "Capacidade (m³/d)", "Part. setor"]]
    tabela(destaque_monitoradas(t1), altura=min(38 + 35 * len(t1), 720))
    fora_top = [e for e in monitoradas if e in emp_ref.index and e not in top.index]
    st.markdown(f'<div class="sumline">Setor: {num_br(total_ref)} m³/d em {len(emp_ref)} empresas e '
                f'{cap_ref["cnpj"].nunique()} plantas.' + (" Monitoradas fora desta lista: " + ", ".join(
                    f"{e} ({int(emp_ref.index.get_loc(e)) + 1}ª)" for e in fora_top) + "." if fora_top else "") + "</div>",
                unsafe_allow_html=True)
    fonte(FONTE_ANP + ".")

    if mes_comp is not None:
        a0 = cap_comp.set_index("cnpj")[med]
        a1 = cap_ref.set_index("cnpj")[med]
        comuns = a1.index.intersection(a0.index)
        mov = pd.concat([
            pd.DataFrame({"cnpj": a1.index.difference(a0.index), "Movimento": "Entrada"}).assign(
                delta=lambda x: a1.reindex(x["cnpj"]).values),
            pd.DataFrame({"cnpj": a0.index.difference(a1.index), "Movimento": "Saída"}).assign(
                delta=lambda x: -a0.reindex(x["cnpj"]).values),
            pd.DataFrame({"cnpj": comuns, "delta": (a1.reindex(comuns) - a0.reindex(comuns)).values}).assign(
                Movimento=lambda x: np.where(x["delta"] > 0, "Ampliação", "Redução")),
        ], ignore_index=True)
        mov = mov[mov["delta"] != 0]
        resumo_mov = mov.groupby("Movimento")["delta"].agg(["count", "sum"])
        info_pl = pd.concat([cap_comp, cap_ref]).drop_duplicates("cnpj", keep="last").set_index("cnpj")
        mov = mov.join(info_pl[["empresa", "municipio", "uf", "razao"]], on="cnpj")

        def consolidar(g):
            tipos = set(g["Movimento"])
            delta = g["delta"].sum()
            if tipos == {"Entrada"}:
                rot = "Entrada"
            elif tipos == {"Saída"}:
                rot = "Saída"
            else:
                rot = ("Ampliação" if delta > 0 else "Redução") + (" (troca de CNPJ)" if {"Entrada", "Saída"} & tipos else "")
            return pd.Series({"Movimento": rot, "delta": delta, "razao": g.sort_values("delta")["razao"].iloc[-1]})

        mov = (mov.groupby(["empresa", "municipio", "uf"], as_index=False)[["Movimento", "delta", "razao"]]
               .apply(consolidar).reset_index(drop=True))
        mov = mov[mov["delta"] != 0]

        c1, c2 = st.columns([3, 1])
        filtro = c2.selectbox("Mostrar", ["Maiores movimentos", "Só usinas monitoradas"], key="t2_f")
        with c1:
            legenda_tab("Principais movimentos de capacidade no período",
                        f"{mes_txt(mes_comp)} → {mes_txt(mes_ref)}, m³/d, por empresa e município")
        mv = mov[mov["empresa"].isin(mon)] if filtro == "Só usinas monitoradas" else mov
        mv = mv.reindex(mv["delta"].abs().sort_values(ascending=False).index).head(20 if filtro == "Maiores movimentos" else 200)
        if mv.empty:
            nota("Sem movimentos no período para esta seleção.")
        else:
            cap_mun = cap_ref.groupby(["empresa", "municipio", "uf"])[med].sum()
            t2 = pd.DataFrame({
                "Movimento": mv["Movimento"].values, "Empresa": mv["empresa"].values, "Razão social (ANP)": mv["razao"].values,
                "Município": mv["municipio"].str.title().values, "UF": mv["uf"].values,
                "Variação (m³/d)": [sinal(v) for v in mv["delta"]],
                f"Capacidade em {mes_txt(mes_ref)}": [num_br(cap_mun.get((e, m_, u_), 0)) for e, m_, u_ in
                                                       zip(mv["empresa"], mv["municipio"], mv["uf"])],
            })
            if COMPACTO:
                t2 = t2[["Movimento", "Empresa", "Variação (m³/d)"]]
            tabela(destaque_monitoradas(t2), altura=min(38 + 35 * len(t2), 740))
        st.markdown('<div class="sumline">Total do período: ' + " · ".join(
            f"{n_}: {int(resumo_mov.loc[n_, 'count'])} ({sinal(resumo_mov.loc[n_, 'sum'])} m³/d)"
            for n_ in ("Entrada", "Ampliação", "Redução", "Saída") if n_ in resumo_mov.index)
            + f" · variação do setor {sinal(total_ref - total_comp)} m³/d. Troca de CNPJ na mesma cidade entra como variação "
              "líquida.</div>", unsafe_allow_html=True)
        fonte(FONTE_ANP + ".")

    # Capacidade por estado
    uf = cap_ref.groupby("uf")[med].sum().sort_values(ascending=False)
    uf = uf[uf > 0].head(12)
    if len(uf):
        legenda_fig(f"{uf.index[0]} concentra {pct(uf.iloc[0] / total_ref, 0)} da capacidade autorizada",
                    f"Capacidade por estado, m³/d, {mes_txt(mes_ref)} · 12 maiores")
        mostrar(barras_ranking(uf, lambda v: f"{num_br(v)}  ({pct(v / total_ref, 1)})", 420, unidade="m³/d"),
                uf.rename("Capacidade (m³/d)").reset_index().rename(columns={"uf": "UF"}), "capacidade_estado")
        fonte(FONTE_ANP + ".")

# ---------------------------------------------------------------------------
# Usinas monitoradas
# ---------------------------------------------------------------------------
with aba_mon:
    if not monitoradas:
        nota("Escolha as usinas do grupo na barra lateral.")
    else:
        k2 = st.radio("Indicador", ["receita", "lucro", "margem"], format_func=lambda x: METRICAS[x][0],
                      horizontal=True, key="g2_k")
        s_set = setor[k2].dropna()
        dm = ind.loc[ind.index.isin(mon), k2].dropna().sort_values(ascending=False)
        if dm.empty:
            nota("Nenhuma usina do grupo tem dados no Valor 1000.")
        else:
            medv = s_set.median()
            n_acima = int((dm > medv).sum())
            legenda_fig(f"{n_acima} das {len(dm)} usinas monitoradas estão acima da mediana do setor em "
                        f"{METRICAS[k2][0].lower()}",
                        f"{METRICAS[k2][0]} ({METRICAS[k2][1]}), exercício {info['ano_atual']} · linha tracejada: mediana do setor "
                        f"({METRICAS[k2][2](medv)}) · à direita, a posição entre as {len(s_set)} empresas")
            s = dm.iloc[::-1]
            fig = go.Figure(go.Bar(x=s.values, y=list(s.index), orientation="h",
                                   marker_color=[DESTAQUE if v >= 0 else NEGATIVO for v in s.values],
                                   text=[f"{METRICAS[k2][2](v)}   {int((s_set > v).sum()) + 1}º" for v in s.values],
                                   textposition="outside", cliponaxis=False,
                                   hovertemplate="%{y}: %{text}<extra></extra>"))
            fig.add_vline(x=medv, line=dict(color=MUTED, width=1.2, dash="dash"))
            lo, hi = min(0, s.min(), medv), max(0, s.max(), medv)
            pad = (hi - lo) * 0.28 or 1
            fig.update_xaxes(showticklabels=False, range=[lo - (pad if lo < 0 else 0), hi + pad])
            fig.update_yaxes(showgrid=False)
            mostrar(estilo(fig, max(240, 60 + 40 * len(s)), legenda=False),
                    dm.rename(METRICAS[k2][0]).reset_index().rename(columns={"index": "Empresa", "empresa": "Empresa"}),
                    f"monitoradas_{k2}")
            fonte(FONTE_VALOR + ".")

        vm = ind[ind.index.isin(mon) & ind["receita"].notna()].sort_values("receita", ascending=False)
        legenda_tab("Empresas do setor no Valor 1000: apenas usinas monitoradas",
                    f"Grupo “{nome_grupo}” · edição {info['edicao']} · última linha: mediana do setor")
        if vm.empty:
            nota("Nenhuma usina do grupo tem dados no Valor 1000.")
        else:
            t4 = pd.DataFrame({
                f"Rank {info['ano_atual']}": [num_br(v) for v in vm["class_atual"]],
                f"Rank {info['ano_ant']}": [num_br(v) for v in vm["class_ant"]],
                "Posições": [sinal(a - b) if pd.notna(a) and pd.notna(b) else "—"
                             for a, b in zip(vm["class_ant"], vm["class_atual"])],
                "Empresa": vm.index, "Sede": vm["sede"].values,
                "Receita (R$ mi)": [num_br(v, 1) for v in vm["receita"]],
                "Var. receita": [pct(v, fracao=False) for v in vm["var_receita"]],
                "Lucro (R$ mi)": [num_br(v, 1) for v in vm["lucro"]],
                "Var. lucro": [pct(v, fracao=False) for v in vm["var_lucro"]],
                "Margem": [pct(v) for v in vm["margem"]],
                "Capacidade (m³/d)": [num_br(v) for v in vm["cap"]], "Part. capacidade": [pct(v) for v in vm["part"]],
            })
            med_row = {c: "" for c in t4.columns}
            med_row.update({"Empresa": "Mediana do setor", "Receita (R$ mi)": num_br(setor["receita"].median(), 1),
                            "Var. receita": pct(setor["var_receita"].median(), fracao=False),
                            "Lucro (R$ mi)": num_br(setor["lucro"].median(), 1),
                            "Var. lucro": pct(setor["var_lucro"].median(), fracao=False),
                            "Margem": pct(setor["margem"].median()), "Capacidade (m³/d)": num_br(setor["cap"].median()),
                            "Part. capacidade": pct(setor["part"].median())})
            t4 = pd.concat([t4, pd.DataFrame([med_row])], ignore_index=True)
            ult = len(t4) - 1
            st.dataframe(t4.style.apply(lambda r: ["background-color: #F2F3F5; font-style: italic" if r.name == ult else ""
                                                   for _ in r], axis=1),
                         hide_index=True, width="stretch", height=38 + 35 * len(t4))
            st.markdown(f'<div class="sumline">Soma do grupo: receita {mm(vm["receita"].sum())} '
                        f'({pct(vm["receita"].sum() / rec_tot) if rec_tot else "—"} do setor), lucro {mm(vm["lucro"].sum())}; '
                        f'{int((vm["lucro"] < 0).sum())} de {len(vm)} com prejuízo. Posições: ganhas (+) ou perdidas (−) '
                        f'no ranking.</div>', unsafe_allow_html=True)
            fonte(f"{FONTE_VALOR}; {FONTE_ANP}, {mes_txt(mes_ref)}.")
        sem_valor = [e for e in monitoradas if e not in vm.index]
        if sem_valor:
            st.markdown(f'<div class="sumline">Sem dado no Valor 1000: {", ".join(sem_valor)}.</div>', unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# Setor no Valor 1000 (lista completa)
# ---------------------------------------------------------------------------
with aba_valor:
    legenda_tab("Empresas do setor no Valor 1000",
                f"{', '.join(setor_sel)} · edição {info['edicao']} (exercício {info['ano_atual']}) · ordenadas pela receita · "
                "usinas monitoradas em destaque")
    vt = ind[ind["no_setor"] | (ind.index.isin(mon) & ind["receita"].notna())].sort_values("receita", ascending=False)
    t3 = pd.DataFrame({
        f"Rank {info['ano_atual']}": [num_br(v) for v in vt["class_atual"]],
        f"Rank {info['ano_ant']}": [num_br(v) for v in vt["class_ant"]],
        "Empresa": vt.index, "Sede": vt["sede"].values, "Setor": vt["setor"].values,
        "Receita (R$ mi)": [num_br(v, 1) for v in vt["receita"]], "Var. receita": [pct(v, fracao=False) for v in vt["var_receita"]],
        "Lucro (R$ mi)": [num_br(v, 1) for v in vt["lucro"]], "Var. lucro": [pct(v, fracao=False) for v in vt["var_lucro"]],
        "Margem": [pct(v) for v in vt["margem"]], "Capacidade (m³/d)": [num_br(v) for v in vt["cap"]],
        "Receita / capacidade (R$ mil por m³/d)": [num_br(v, 1) for v in vt["rec_cap"]],
    })
    if COMPACTO:
        t3 = t3[[f"Rank {info['ano_atual']}", "Empresa", "Receita (R$ mi)", "Margem"]]
    tabela(destaque_monitoradas(t3), altura=min(38 + 35 * len(t3), 640))
    st.markdown(f'<div class="sumline">{len(setor)} empresas · receita mediana {mm(setor["receita"].median())} · margem '
                f'líquida mediana {pct(setor["margem"].median())} · capacidade da ANP em {mes_txt(mes_ref)} ("—" sem '
                f'vínculo com a ANP).</div>', unsafe_allow_html=True)
    fonte(f"{FONTE_VALOR}; {FONTE_ANP}.")
    exp = vt.reset_index().rename(columns={"index": "empresa"})[
        ["empresa", "class_atual", "class_ant", "sede", "setor", "receita", "var_receita", "lucro", "var_lucro", "margem",
         "cap", "part", "rec_cap"]]
    c1, c2 = st.columns([1, 3])
    c1.download_button("Exportar CSV (pt-BR)", exp.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                       file_name="empresas_setor.csv", mime="text/csv", type="primary")
    c2.markdown('<p class="note">Exporta a lista acima com separador ponto e vírgula e vírgula decimal, pronta para o '
                'Excel em português.</p>', unsafe_allow_html=True)

    with st.expander("Fontes e vínculos entre as bases"):
        st.markdown(
            f"- **ANP**: Painel Dinâmico de Produtores de Etanol, com dados declarados pelos agentes no Sistema de "
            f"Informações de Movimentação de Produtos (Simp); capacidades autorizadas de anidro e hidratado por planta e "
            f"mês ({mes_txt(MESES[0])} a {mes_txt(MESES[-1])}).\n"
            f"- **Valor 1000**: edição {info['edicao']}, arquivo `{info['arquivo']}`; receita e lucro em R$ milhões; "
            f"margem = lucro ÷ receita.\n"
            "- **Vínculos**: `mapa_empresas.csv` liga cada empresa do Valor às raízes de CNPJ (8 primeiros dígitos) na "
            "ANP. Empresas da ANP sem vínculo aparecem pela razão social. Vínculos “grupo – conferir” devem ser validados."
        )
        m = mapa.copy()
        cap_raiz = cap_ref.groupby("raiz")[med].sum()
        m["Capacidade no mês (m³/d)"] = [num_br(cap_raiz.get(r, np.nan)) for r in m["raiz"]]
        tabela(m.rename(columns={"empresa": "Empresa", "raiz": "Raiz CNPJ", "razao_anp": "Razão social na ANP",
                                 "vinculo": "Vínculo"}), altura=300)
        sem = valor.loc[valor["setor"].isin(setor_sel) & ~valor["empresa"].isin(mapa["empresa"]), "empresa"].tolist()
        if sem:
            st.caption("Sem vínculo com a ANP (sem capacidade de etanol registrada ou não identificadas): " + ", ".join(sem) + ".")
