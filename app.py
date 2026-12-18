"""
Monitoramento Usinas
Capacidade autorizada de produção de etanol (ANP) + indicadores financeiros (Valor 1000).

Usa exclusivamente as duas fontes e apenas estatística descritiva (mediana, quartis, participações).

Arquivos (na raiz do repositório ou em qualquer subpasta):
  • Etanol_Capacidade_*.csv     → ANP – Painel Dinâmico de Produtores de Etanol (todos os CSVs são somados)
  • *.xlsx                      → Lista Valor 1000 (usa o arquivo mais recente pelo nome)
  • mapa_empresas.csv           → vínculo entre a empresa do Valor e a raiz do CNPJ na ANP
  • grupos_monitoramento.csv    → grupos de usinas monitoradas (colunas: Grupo, Empresa)
"""
import re
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="Monitoramento Usinas", page_icon="🌾", layout="wide")

RAIZ = Path(__file__).parent

# --------------------------------------------------------------------------------------
# Estilo (inspirado no theme_bw do ggplot2)
# --------------------------------------------------------------------------------------
FONTE = "Helvetica, Arial, sans-serif"
TINTA, TINTA_2, TINTA_3 = "#1A1A1A", "#595959", "#8C8C8C"
GRADE, BORDA = "#EBEBEB", "#333333"
SETOR = "#BDBDBD"          # empresas do setor
MONIT = "#1F3A5F"          # usinas monitoradas
IQR = "rgba(120,120,120,0.16)"

GRUPO_PADRAO = {"Grupo principal": ["Cocal", "Grupo CMAA", "Uisa", "Usina Caeté", "Usina Batatais",
                                    "Usina Santa Fé", "Usina Coruripe"]}
NOVO = "➕ Criar novo grupo"

MEDIDAS = {
    "soma": ("Anidro + hidratado", "Capacidade autorizada de etanol anidro + hidratado (m³/d)"),
    "hidratado": ("Hidratado", "Capacidade autorizada de etanol hidratado (m³/d)"),
    "anidro": ("Anidro", "Capacidade autorizada de etanol anidro (m³/d)"),
}
FONTE_ANP = "ANP – Painel Dinâmico de Produtores de Etanol (Simp)"


# --------------------------------------------------------------------------------------
# Formatação
# --------------------------------------------------------------------------------------
def br(v, casas=0):
    return f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fmt(v, tipo="num"):
    if v is None or pd.isna(v) or (isinstance(v, float) and not np.isfinite(v)):
        return "–"
    if tipo == "pct":
        return br(v * 100, 1) + "%"
    if tipo == "pct_raw":
        return br(v, 1) + "%"
    if tipo == "mm":
        return br(v, 1)
    if tipo == "dec":
        return br(v, 1)
    return br(v, 0)


def fmt_var(v, v0):
    if pd.isna(v) or pd.isna(v0) or v0 == 0:
        return "–"
    d = (v - v0) / abs(v0) * 100
    return f"{'+' if d >= 0 else ''}{br(d, 1)}%"


def sinal(v, casas=0, suf=""):
    return "–" if pd.isna(v) else f"{'+' if v >= 0 else ''}{br(v, casas)}{suf}"


def mes_txt(d):
    return f"{d:%m/%Y}"


# --------------------------------------------------------------------------------------
# Localização e carga dos dados
# --------------------------------------------------------------------------------------
def localizar_arquivos():
    """Procura os arquivos em qualquer pasta do repositório (raiz, data/, data/anp/…)."""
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
    valor, info_valor = carregar_valor(arq_valor)
    mapa = carregar_mapa(arq_mapa)
    grupos_salvos = carregar_grupos(arq_grupos)
except Exception as e:
    st.error(f"Não consegui ler os dados: {e}.\n\nConfira se os arquivos da ANP (`Etanol_Capacidade_*.csv`), a "
             "planilha do Valor 1000 (`.xlsx`) e `mapa_empresas.csv` estão no repositório.")
    st.stop()

FONTE_VALOR = f"Valor 1000 {info_valor['edicao']}"

# "Empresa" na ANP: nome do Valor quando há vínculo; senão, a razão social mais recente da raiz do CNPJ
nome_raiz = anp.sort_values("data").groupby("raiz")["razao"].last()
nome_raiz = nome_raiz.str.replace(r"\s*-?\s*EM RECUPERA[ÇC][ÃA]O JUDICIAL", " (RJ)", regex=True, case=False).str.strip()
raiz_empresa = dict(zip(mapa["raiz"], mapa["empresa"]))
anp["empresa"] = anp["raiz"].map(raiz_empresa).fillna(anp["raiz"].map(nome_raiz))
MESES = [pd.Timestamp(m) for m in sorted(anp["data"].unique())]

# --------------------------------------------------------------------------------------
# Barra lateral: período, setor e grupo de monitoramento
# --------------------------------------------------------------------------------------
st.sidebar.title("Monitoramento Usinas")

mes_ref = st.sidebar.selectbox("Mês de referência (ANP)", MESES[::-1], format_func=mes_txt, index=0)
opcoes_comp = [m for m in MESES if m < mes_ref][::-1]
idx12 = next((i for i, m in enumerate(opcoes_comp) if m <= mes_ref - pd.DateOffset(months=12)), 0)
mes_comp = st.sidebar.selectbox("Comparar com", opcoes_comp, format_func=mes_txt, index=idx12) if opcoes_comp else None
med = st.sidebar.radio("Medida de capacidade", list(MEDIDAS), format_func=lambda k: MEDIDAS[k][0], index=0,
                       help="A ANP autoriza separadamente anidro e hidratado; a soma é a capacidade autorizada total, "
                            "não a produção simultânea possível.")
setores = sorted(valor["setor"].dropna().unique())
setor_sel = st.sidebar.multiselect("Setor de referência (Valor 1000)", setores,
                                   default=["Bioenergia"] if "Bioenergia" in setores else setores[:1])

cap_ref = anp[anp["data"] == mes_ref]
cap_comp = anp[anp["data"] == mes_comp] if mes_comp is not None else anp.iloc[0:0]

# Universo de empresas que podem ser monitoradas: todas do Valor 1000 + todas com capacidade na ANP
universo = sorted(set(valor["empresa"]) | set(anp.loc[anp["data"] >= MESES[max(0, len(MESES) - 24)], "empresa"]),
                  key=lambda x: x.lower())

st.sidebar.markdown("---")
st.sidebar.markdown("**Usinas monitoradas**")
if "grupos_sessao" not in st.session_state:
    st.session_state.grupos_sessao = {k: list(v) for k, v in grupos_salvos.items()}
grupos = st.session_state.grupos_sessao
if "_proximo_grupo" in st.session_state:          # troca de grupo pedida por um botão na execução anterior
    st.session_state.grupo_escolhido = st.session_state.pop("_proximo_grupo")
escolha = st.sidebar.selectbox("Grupo de monitoramento", list(grupos) + [NOVO], key="grupo_escolhido")

if escolha == NOVO:
    nome_grupo = st.sidebar.text_input("Nome do novo grupo", value="Novo grupo", key="nome_novo")
    membros_ini = []
else:
    nome_grupo = escolha
    membros_ini = [e for e in grupos[escolha] if e in universo]

monitoradas = st.sidebar.multiselect(
    "Usinas do grupo", universo, default=membros_ini, key=f"membros_{escolha}",
    help="Lista com todas as empresas do Valor 1000 e todas as empresas com capacidade na ANP. "
         "Usinas só da ANP aparecem apenas nos indicadores de capacidade.")
ausentes = [e for e in (grupos.get(escolha, []) if escolha != NOVO else []) if e not in universo]
if ausentes:
    st.sidebar.caption("Não encontradas nos dados: " + ", ".join(ausentes))

c1, c2 = st.sidebar.columns(2)
if c1.button("Salvar no app", width="stretch", disabled=not monitoradas or not nome_grupo.strip()):
    grupos[nome_grupo.strip()] = list(monitoradas)
    st.session_state._proximo_grupo = nome_grupo.strip()
    st.rerun()
if c2.button("Excluir grupo", width="stretch", disabled=escolha == NOVO or len(grupos) <= 1):
    grupos.pop(escolha, None)
    st.session_state._proximo_grupo = next(iter(grupos))
    st.rerun()
csv_grupos = pd.DataFrame([{"Grupo": g, "Empresa": e} for g, es in grupos.items() for e in es])
st.sidebar.download_button("Baixar grupos (CSV)", csv_grupos.to_csv(index=False).encode("utf-8-sig"),
                           "grupos_monitoramento.csv", "text/csv", width="stretch")
st.sidebar.caption("“Salvar no app” vale até fechar a página. Para manter o grupo de forma permanente, baixe o CSV e "
                   "substitua `grupos_monitoramento.csv` no GitHub.")

mon = set(monitoradas)
ROT_MED = MEDIDAS[med][1]


# --------------------------------------------------------------------------------------
# Indicadores por empresa
# --------------------------------------------------------------------------------------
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
ind["ufs"] = emp_ref["ufs"].reindex(ind.index)
ind["pct_anidro"] = (emp_ref["anidro"] / (emp_ref["anidro"] + emp_ref["hidratado"])).reindex(ind.index)
ind["rec_cap"] = (ind["receita"] * 1000 / ind["cap"]).where(ind["cap"] > 0)

# chave -> (rótulo, formato, base de comparação, escala log)
INDICADORES = {
    "receita": ("Receita líquida (R$ MM)", "mm", "valor", True),
    "var_receita": ("Variação da receita (%)", "pct_raw", "valor", False),
    "lucro": ("Lucro líquido (R$ MM)", "mm", "valor", False),
    "var_lucro": ("Variação do lucro (%)", "pct_raw", "valor", False),
    "margem": ("Margem líquida (%)", "pct", "valor", False),
    "cap": (f"Capacidade – {MEDIDAS[med][0].lower()} (m³/d)", "num", "anp", True),
    "var_cap": (f"Variação da capacidade vs {mes_txt(mes_comp) if mes_comp is not None else '—'} (%)",
                "pct_raw", "anp", False),
    "pct_anidro": ("% anidro na capacidade", "pct", "anp", False),
    "rec_cap": ("Receita por capacidade (R$ mil por m³/d)", "dec", "ambas", False),
}


def resumo(s):
    s = pd.Series(s).dropna()
    if s.empty:
        return dict(n=0, q1=np.nan, med=np.nan, q3=np.nan, mn=np.nan, mx=np.nan)
    return dict(n=len(s), q1=s.quantile(.25), med=s.median(), q3=s.quantile(.75), mn=s.min(), mx=s.max())


def quartil(v, s):
    r = resumo(s)
    if pd.isna(v) or r["n"] < 2:
        return "–"
    if v < r["q1"]:
        return "abaixo do 1º quartil"
    if v > r["q3"]:
        return "acima do 3º quartil"
    return "entre 1º quartil e mediana" if v < r["med"] else "entre mediana e 3º quartil"


def ticks_log(lo, hi):
    decadas = np.log10(hi) - np.log10(lo)
    mult = (1, 2, 5) if decadas <= 2.2 else (1, 3) if decadas <= 3.5 else (1,)
    vals = [m * 10 ** e for e in range(int(np.floor(np.log10(lo))), int(np.ceil(np.log10(hi))) + 1) for m in mult]
    vals = [v for v in vals if lo <= v <= hi]
    return dict(type="log", tickvals=vals, ticktext=[br(v) for v in vals])


# --------------------------------------------------------------------------------------
# Tema e componentes de relatório
# --------------------------------------------------------------------------------------
EIXO_BW = dict(showgrid=True, gridcolor=GRADE, gridwidth=0.8, zeroline=False, showline=True, linecolor=BORDA,
               linewidth=1, mirror=True, ticks="outside", ticklen=4, tickcolor=BORDA,
               tickfont=dict(size=11, color=TINTA_2), title_font=dict(size=12.5, color=TINTA))


def tema_bw(fig, altura, titulo, subtitulo="", legenda=False, fonte="", margem=None):
    m = dict(l=75, r=30, t=90, b=115 if legenda else 80)
    m.update(margem or {})
    area = max(altura - m["t"] - m["b"], 100)
    sub = f"<br><span style='font-size:12.5px;color:{TINTA_2};font-weight:normal'>{subtitulo}</span>" if subtitulo else ""
    fig.update_layout(
        template="none", height=altura, separators=",.", paper_bgcolor="white", plot_bgcolor="white",
        font=dict(family=FONTE, size=12, color=TINTA), margin=m, showlegend=legenda,
        legend=dict(orientation="h", x=0, xanchor="left", y=-64 / area, yanchor="top", title=None,
                    font=dict(size=11.5), itemsizing="constant"),
        hoverlabel=dict(bgcolor="white", bordercolor="#BFBFBF", font=dict(family=FONTE, size=12, color=TINTA)),
        title=dict(text=f"<b>{titulo}</b>{sub}", x=0, xref="paper", xanchor="left", y=1 - 18 / altura,
                   yanchor="top", font=dict(size=15.5, weight=400)),
    )
    fig.update_xaxes(**EIXO_BW)
    fig.update_yaxes(**EIXO_BW)
    if fonte:
        fig.add_annotation(xref="paper", yref="paper", x=1, y=0, yshift=-m["b"] + 12, xanchor="right",
                           yanchor="bottom", showarrow=False, text=f"Fonte: {fonte}", font=dict(size=10, color=TINTA_3))
    return fig


def rotulos_sem_sobreposicao(px, py, textos, largura, altura):
    """Deslocamento (pixels) de cada rótulo evitando pontos e outros rótulos (ideia do ggrepel)."""
    cand = [(0, -14), (0, 14), (26, -10), (-26, -10), (26, 10), (-26, 10), (42, 0), (-42, 0),
            (0, -28), (0, 28), (42, -22), (-42, -22), (42, 22), (-42, 22)]
    caixas, saida = [], []
    for cx, cy, t in zip(px, py, textos):
        if not t:
            saida.append((0, 0))
            continue
        w, h = 6.3 * len(t) + 6, 14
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


def titulo_tabela(texto, nota=None):
    st.markdown(f"<div style='font-weight:600;font-size:15.5px;margin-top:10px;color:{TINTA}'>{texto}</div>"
                + (f"<div style='font-size:12.5px;color:{TINTA_2};margin-bottom:4px'>{nota}</div>" if nota else ""),
                unsafe_allow_html=True)


def fonte_tabela(texto):
    st.markdown(f"<div style='font-size:11px;color:{TINTA_3};text-align:right;margin-top:-6px'>Fonte: {texto}</div>",
                unsafe_allow_html=True)


def negrito_monitoradas(df, col="Empresa"):
    return df.style.apply(lambda row: ["font-weight: bold; background-color: #EEF2F6" if row[col] in mon else ""
                                       for _ in row], axis=1)


_n = iter(range(10_000))


def mostrar(fig):
    st.plotly_chart(fig, width="stretch", key=f"g{next(_n)}",
                    config={"displaylogo": False, "toImageButtonOptions": {"format": "png", "scale": 2}})


# --------------------------------------------------------------------------------------
# Cabeçalho
# --------------------------------------------------------------------------------------
st.title("Monitoramento Usinas")
part_mon = emp_ref[emp_ref.index.isin(mon)]["cap"].sum() / total_ref if total_ref else np.nan
st.caption(
    f"Capacidade: ANP, {mes_txt(mes_ref)}" + (f" vs {mes_txt(mes_comp)}" if mes_comp is not None else "")
    + f" · Indicadores: Valor 1000 {info_valor['edicao']} (exercício {info_valor['ano_atual']}) · "
    + f"Grupo de monitoramento **{nome_grupo}**: {len(monitoradas)} usina(s) monitorada(s), {fmt(part_mon, 'pct')} da capacidade do setor"
)

# ======================================================================================
# GRÁFICO 1 · Dispersão: capacidade autorizada × receita
# ======================================================================================
d = ind[["cap", "receita", "no_setor"]].dropna(subset=["cap", "receita"])
d = d[(d["no_setor"] | d.index.isin(mon)) & (d["cap"] > 0) & (d["receita"] > 0)]
if len(d) < 2:
    st.info("Sem empresas suficientes com dados nas duas bases.")
else:
    lx, hx = d["cap"].min() / 1.6, d["cap"].max() * 1.6
    ly, hy = d["receita"].min() / 1.6, d["receita"].max() * 1.6
    fig = go.Figure()
    ref = d[d["no_setor"]]
    fig.add_vline(x=ref["cap"].median(), line=dict(color=TINTA_3, width=0.8, dash="dash"))
    fig.add_hline(y=ref["receita"].median(), line=dict(color=TINTA_3, width=0.8, dash="dash"))
    for grupo_, cor_, tam_, nome_ in ((~d.index.isin(mon), SETOR, 8, "Setor"),
                                     (d.index.isin(mon), MONIT, 11, "Usinas monitoradas")):
        sub = d[grupo_]
        if sub.empty:
            continue
        fig.add_scatter(x=sub["cap"], y=sub["receita"], mode="markers", name=nome_,
                        marker=dict(size=tam_, color=cor_, line=dict(color="white", width=1)),
                        customdata=[[e, fmt(r_["cap"]), fmt(r_["receita"], "mm")] for e, r_ in sub.iterrows()],
                        hovertemplate="<b>%{customdata[0]}</b><br>Capacidade: %{customdata[1]} m³/d<br>"
                                      "Receita líquida: R$ %{customdata[2]} MM<extra></extra>")
    W, H = 1000, 420
    tx = lambda v: (np.log10(v) - np.log10(lx)) / (np.log10(hx) - np.log10(lx)) * W
    ty = lambda v: H - (np.log10(v) - np.log10(ly)) / (np.log10(hy) - np.log10(ly)) * H
    ordem_rot = list(d[d.index.isin(mon)].index) + list(d[~d.index.isin(mon)].index)
    offs = rotulos_sem_sobreposicao([tx(d.at[e, "cap"]) for e in ordem_rot], [ty(d.at[e, "receita"]) for e in ordem_rot],
                                    [e if e in mon else "" for e in ordem_rot], W, H)
    for e, (ox, oy) in zip(ordem_rot, offs):
        if e not in mon:
            continue
        longe = abs(ox) > 25 or abs(oy) > 20
        fig.add_annotation(x=np.log10(d.at[e, "cap"]), y=np.log10(d.at[e, "receita"]), text=e, ax=ox, ay=oy,
                           showarrow=True, arrowhead=0, arrowwidth=0.6, standoff=6,
                           arrowcolor="#9A9A9A" if longe else "rgba(0,0,0,0)", font=dict(size=11, color=MONIT))
    tema_bw(fig, 600, "Gráfico 1 · Capacidade autorizada × receita líquida",
            f"{int(d['no_setor'].sum())} empresas de {', '.join(setor_sel)} com dados no Valor 1000 e na ANP · capacidade "
            f"em {mes_txt(mes_ref)} · receita do exercício {info_valor['ano_atual']} · tracejado: medianas do setor",
            legenda=True, fonte=f"{FONTE_VALOR}; {FONTE_ANP}")
    fig.update_xaxes(title_text=ROT_MED.replace("Capacidade autorizada de etanol ", "Capacidade – "),
                     range=[np.log10(lx), np.log10(hx)], **ticks_log(lx, hx))
    fig.update_yaxes(title_text="Receita líquida (R$ MM)", range=[np.log10(ly), np.log10(hy)], **ticks_log(ly, hy))
    mostrar(fig)
    fora = [e for e in monitoradas if e not in d.index]
    st.caption("Escalas log nos dois eixos."
               + (f" Fora do gráfico por falta de dado em uma das bases: {', '.join(fora)}." if fora else ""))

st.divider()

# ======================================================================================
# GRÁFICO 2 · Usinas monitoradas × receita ou lucro líquido
# ======================================================================================
c1, _ = st.columns([2, 3])
k2 = c1.radio("Indicador do Gráfico 2", ["receita", "lucro"], format_func=lambda k: INDICADORES[k][0],
              horizontal=True, key="g2_k")
lab2 = INDICADORES[k2][0]
s_setor = ind.loc[ind["no_setor"], k2].dropna()
dm = ind.loc[ind.index.isin(mon), [k2]].dropna().sort_values(k2)
log2 = k2 == "receita"
if log2:
    dm, s_setor = dm[dm[k2] > 0], s_setor[s_setor > 0]
if dm.empty:
    st.info("Nenhuma usina monitorada tem dados no Valor 1000.")
else:
    r = resumo(s_setor)
    todos = pd.concat([dm[k2], pd.Series([r["q1"], r["q3"], r["med"]])]).dropna()
    if log2:
        lo, hi = todos.min() / 1.4, todos.max() * 1.4
    else:
        pad = (todos.max() - todos.min()) * 0.1 or 1
        lo, hi = min(todos.min(), 0) - pad, max(todos.max(), 0) + pad
    fig = go.Figure()
    fig.add_vrect(x0=r["q1"], x1=r["q3"], fillcolor=IQR, line_width=0, layer="below")
    fig.add_vline(x=r["med"], line=dict(color=TINTA_2, width=1, dash="dash"), layer="below",
                  annotation_text=f"mediana do setor {fmt(r['med'], 'mm')}", annotation_position="top",
                  annotation_font=dict(size=10.5, color=TINTA_2))
    if not log2:
        fig.add_vline(x=0, line=dict(color=BORDA, width=0.8))
    for e, v in dm[k2].items():
        fig.add_scatter(x=[r["med"], v], y=[e, e], mode="lines", line=dict(color="#C8C8C8", width=1.4),
                        showlegend=False, hoverinfo="skip")
    fig.add_scatter(x=dm[k2], y=dm.index, mode="markers", showlegend=False,
                    marker=dict(size=12, color=MONIT, line=dict(color="white", width=1)),
                    customdata=[[fmt(v, "mm"), quartil(v, s_setor)] for v in dm[k2]],
                    hovertemplate="<b>%{y}</b><br>R$ %{customdata[0]} MM<br>%{customdata[1]} do setor<extra></extra>")
    for e, v in dm[k2].items():
        pos = int((s_setor > v).sum()) + 1
        fig.add_annotation(x=1.01, xref="paper", y=e, yref="y", xanchor="left", showarrow=False,
                           text=f"<b>{fmt(v, 'mm')}</b>  <span style='color:{TINTA_3}'>{pos}º de {r['n'] + (0 if e in s_setor.index else 1)}</span>",
                           font=dict(size=11, color=TINTA))
    tema_bw(fig, 170 + 44 * len(dm), f"Gráfico 2 · Usinas monitoradas × {lab2.split(' (')[0].lower()}",
            f"R$ milhões · exercício {info_valor['ano_atual']} · faixa cinza: 1º a 3º quartil do setor · tracejado: mediana "
            f"do setor · à direita: valor e posição no setor ({r['n']} empresas de {', '.join(setor_sel)})",
            fonte=FONTE_VALOR, margem=dict(r=170, l=200, t=95))
    if log2:
        fig.update_xaxes(title_text=lab2, range=[np.log10(lo), np.log10(hi)], **ticks_log(lo, hi))
    else:
        fig.update_xaxes(title_text=lab2, range=[lo, hi], tickformat=",.0f")
    fig.update_yaxes(showgrid=True, tickfont=dict(size=12, color=TINTA))
    mostrar(fig)
    sem_valor = [e for e in monitoradas if e not in dm.index]
    st.caption(("Escala log. " if log2 else "") + "Posição: ordem do maior para o menor valor entre as empresas do setor."
               + (f" Sem dado no Valor 1000: {', '.join(sem_valor)}." if sem_valor else ""))

st.divider()

# ======================================================================================
# TABELA 1 · Maiores empresas por capacidade autorizada
# ======================================================================================
c1, c2 = st.columns([3, 1])
n_top = c2.selectbox("Linhas", [15, 30, 50, "Todas"], index=0, key="t1_n")
top = emp_ref if n_top == "Todas" else emp_ref.head(int(n_top))
with c1:
    titulo_tabela("Tabela 1 · Maiores empresas por capacidade autorizada",
                  f"{ROT_MED} · {mes_txt(mes_ref)} · destaque: usinas monitoradas")
share = emp_ref["cap"] / total_ref
t1 = pd.DataFrame({
    "Pos.": [int(emp_ref.index.get_loc(e)) + 1 for e in top.index],
    "Empresa": top.index,
    "Capacidade (m³/d)": [fmt(v) for v in top["cap"]],
    "Part. setor": [fmt(v, "pct") for v in share.reindex(top.index)],
    "Part. acumulada": [fmt(v, "pct") for v in share.cumsum().reindex(top.index)],
    f"Var. vs {mes_txt(mes_comp) if mes_comp is not None else '—'}": [fmt_var(v, emp_comp["cap"].get(e, np.nan))
                                                                       for e, v in top["cap"].items()],
    "% anidro": [fmt(a / (a + h), "pct") if (a + h) else "–" for a, h in zip(top["anidro"], top["hidratado"])],
    "Plantas": top["plantas"].values,
    "UFs": top["ufs"].values,
})
st.dataframe(negrito_monitoradas(t1), hide_index=True, width="stretch",
             height=min(38 + 35 * len(t1), 720))
fora_top = [e for e in monitoradas if e in emp_ref.index and e not in top.index]
st.caption(f"Setor: {fmt(total_ref)} m³/d em {len(emp_ref)} empresas e {cap_ref['cnpj'].nunique()} plantas."
           + (f" Monitoradas fora desta lista: " + ", ".join(f"{e} ({int(emp_ref.index.get_loc(e)) + 1}º)"
                                                             for e in fora_top) + "." if fora_top else ""))
fonte_tabela(FONTE_ANP)

# ======================================================================================
# TABELA 2 · Principais movimentos de capacidade no período
# ======================================================================================
if mes_comp is not None:
    a0 = cap_comp.set_index("cnpj")[med]
    a1 = cap_ref.set_index("cnpj")[med]
    comuns_idx = a1.index.intersection(a0.index)
    mov = pd.concat([
        pd.DataFrame({"cnpj": a1.index.difference(a0.index), "Movimento": "Entrada"}).assign(
            delta=lambda x: a1.reindex(x["cnpj"]).values),
        pd.DataFrame({"cnpj": a0.index.difference(a1.index), "Movimento": "Saída"}).assign(
            delta=lambda x: -a0.reindex(x["cnpj"]).values),
        pd.DataFrame({"cnpj": comuns_idx, "delta": (a1.reindex(comuns_idx) - a0.reindex(comuns_idx)).values}).assign(
            Movimento=lambda x: np.where(x["delta"] > 0, "Ampliação", "Redução")),
    ], ignore_index=True)
    mov = mov[mov["delta"] != 0]
    resumo_mov = mov.groupby("Movimento")["delta"].agg(["count", "sum"])
    # Consolida por empresa e município: troca de CNPJ dentro da mesma empresa e cidade não vira entrada + saída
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
        return pd.Series({"Movimento": rot, "delta": delta, "razao": g.sort_values("delta")["razao"].iloc[-1],
                          "cnpj": g.sort_values("delta")["cnpj"].iloc[-1]})

    mov = (mov.groupby(["empresa", "municipio", "uf"], as_index=False)[["Movimento", "delta", "razao", "cnpj"]]
           .apply(consolidar).reset_index(drop=True))
    mov = mov[mov["delta"] != 0]

    c1, c2 = st.columns([3, 1])
    filtro = c2.selectbox("Mostrar", ["Maiores movimentos", "Só usinas monitoradas"], key="t2_f")
    with c1:
        titulo_tabela("Tabela 2 · Principais movimentos de capacidade no período",
                      f"{mes_txt(mes_comp)} → {mes_txt(mes_ref)} · m³/d · por empresa e município")
    if filtro == "Só usinas monitoradas":
        mov_v = mov[mov["empresa"].isin(mon)]
    else:
        mov_v = mov.reindex(mov["delta"].abs().sort_values(ascending=False).index).head(20)
    if mov_v.empty:
        st.caption("Sem movimentos no período para esta seleção.")
    else:
        mov_v = mov_v.reindex(mov_v["delta"].abs().sort_values(ascending=False).index)
        cap_mun = cap_ref.groupby(["empresa", "municipio", "uf"])[med].sum()
        t2 = pd.DataFrame({
            "Movimento": mov_v["Movimento"].values, "Empresa": mov_v["empresa"].values,
            "Razão social (ANP)": mov_v["razao"].values, "Município": mov_v["municipio"].str.title().values,
            "UF": mov_v["uf"].values, "Variação (m³/d)": [sinal(v) for v in mov_v["delta"]],
            f"Capacidade em {mes_txt(mes_ref)}": [fmt(cap_mun.get((e, m_, u_), 0)) for e, m_, u_ in
                                                   zip(mov_v["empresa"], mov_v["municipio"], mov_v["uf"])],
        })
        st.dataframe(negrito_monitoradas(t2), hide_index=True, width="stretch", height=min(38 + 35 * len(t2), 740))
    partes_mov = [f"{nome_}: {int(resumo_mov.loc[nome_, 'count'])} ({sinal(resumo_mov.loc[nome_, 'sum'])} m³/d)"
                  for nome_ in ("Entrada", "Ampliação", "Redução", "Saída") if nome_ in resumo_mov.index]
    st.caption("Total do período – " + " · ".join(partes_mov)
               + f" · variação do setor {sinal(total_ref - total_comp)} m³/d. Na tabela, os movimentos estão "
                 "consolidados por empresa e município: troca de CNPJ na mesma cidade entra como variação líquida.")
    fonte_tabela(FONTE_ANP)

# ======================================================================================
# TABELA 3 · Empresas do setor no Valor 1000
# ======================================================================================
titulo_tabela("Tabela 3 · Empresas do setor no Valor 1000",
              f"{', '.join(setor_sel)} · edição {info_valor['edicao']} (exercício {info_valor['ano_atual']}) · ordenadas "
              f"pela receita · destaque: usinas monitoradas")
vt = ind[ind["no_setor"] | (ind.index.isin(mon) & ind["receita"].notna())].sort_values("receita", ascending=False)
t3 = pd.DataFrame({
    f"Rank {info_valor['ano_atual']}": [fmt(v) for v in vt["class_atual"]],
    f"Rank {info_valor['ano_ant']}": [fmt(v) for v in vt["class_ant"]],
    "Empresa": vt.index, "Sede": vt["sede"].values, "Setor": vt["setor"].values,
    "Receita (R$ MM)": [fmt(v, "mm") for v in vt["receita"]],
    "Var. receita": [fmt(v, "pct_raw") for v in vt["var_receita"]],
    "Lucro (R$ MM)": [fmt(v, "mm") for v in vt["lucro"]],
    "Var. lucro": [fmt(v, "pct_raw") for v in vt["var_lucro"]],
    "Margem": [fmt(v, "pct") for v in vt["margem"]],
    "Capacidade (m³/d)": [fmt(v) for v in vt["cap"]],
    "Receita / capacidade (R$ mil por m³/d)": [fmt(v, "dec") for v in vt["rec_cap"]],
})
st.dataframe(negrito_monitoradas(t3), hide_index=True, width="stretch", height=min(38 + 35 * len(t3), 620))
rv = resumo(ind.loc[ind["no_setor"], "receita"])
st.caption(f"Setor: {rv['n']} empresas · receita mediana R$ {fmt(rv['med'], 'mm')} MM (Q1 {fmt(rv['q1'], 'mm')} · "
           f"Q3 {fmt(rv['q3'], 'mm')}) · margem líquida mediana {fmt(ind.loc[ind['no_setor'], 'margem'].median(), 'pct')}. "
           f"Capacidade da ANP em {mes_txt(mes_ref)}; “–” quando a empresa não tem vínculo com a ANP.")
fonte_tabela(f"{FONTE_VALOR}; {FONTE_ANP}")

# ======================================================================================
# TABELA 4 · Empresas do setor no Valor 1000 (apenas usinas monitoradas)
# ======================================================================================
titulo_tabela("Tabela 4 · Empresas do setor no Valor 1000 – apenas usinas monitoradas",
              f"Grupo de monitoramento: {nome_grupo} · edição {info_valor['edicao']} (exercício {info_valor['ano_atual']}) · "
              "última linha: mediana do setor")
vm = ind[ind.index.isin(mon) & ind["receita"].notna()].sort_values("receita", ascending=False)
if vm.empty:
    st.info("Nenhuma usina monitorada tem dados no Valor 1000.")
else:
    setor_v = ind[ind["no_setor"]]
    linhas_t4 = pd.DataFrame({
        f"Rank {info_valor['ano_atual']}": [fmt(v) for v in vm["class_atual"]],
        f"Rank {info_valor['ano_ant']}": [fmt(v) for v in vm["class_ant"]],
        "Variação no rank": [sinal(a - b) if pd.notna(a) and pd.notna(b) else "–"
                             for a, b in zip(vm["class_ant"], vm["class_atual"])],
        "Empresa": vm.index, "Sede": vm["sede"].values,
        "Receita (R$ MM)": [fmt(v, "mm") for v in vm["receita"]],
        "Var. receita": [fmt(v, "pct_raw") for v in vm["var_receita"]],
        "Lucro (R$ MM)": [fmt(v, "mm") for v in vm["lucro"]],
        "Var. lucro": [fmt(v, "pct_raw") for v in vm["var_lucro"]],
        "Margem": [fmt(v, "pct") for v in vm["margem"]],
        "Capacidade (m³/d)": [fmt(v) for v in vm["cap"]],
        "Part. capacidade setor": [fmt(v, "pct") for v in vm["part"]],
        "Receita / capacidade (R$ mil por m³/d)": [fmt(v, "dec") for v in vm["rec_cap"]],
    })
    mediana = {c: "" for c in linhas_t4.columns}
    mediana.update({
        "Empresa": f"Mediana do setor ({int(setor_v['receita'].notna().sum())} empresas)",
        "Receita (R$ MM)": fmt(setor_v["receita"].median(), "mm"),
        "Var. receita": fmt(setor_v["var_receita"].median(), "pct_raw"),
        "Lucro (R$ MM)": fmt(setor_v["lucro"].median(), "mm"),
        "Var. lucro": fmt(setor_v["var_lucro"].median(), "pct_raw"),
        "Margem": fmt(setor_v["margem"].median(), "pct"),
        "Capacidade (m³/d)": fmt(setor_v["cap"].median()),
        "Part. capacidade setor": fmt(setor_v["part"].median(), "pct"),
        "Receita / capacidade (R$ mil por m³/d)": fmt(setor_v["rec_cap"].median(), "dec"),
    })
    t4 = pd.concat([linhas_t4, pd.DataFrame([mediana])], ignore_index=True)
    ult = len(t4) - 1
    sty = t4.style.apply(lambda row: ["background-color: #F2F2F2; font-style: italic" if row.name == ult else ""
                                      for _ in row], axis=1)
    st.dataframe(sty, hide_index=True, width="stretch", height=38 + 35 * len(t4))
    tot_r = vm["receita"].sum()
    st.caption(f"Soma das monitoradas: receita R$ {fmt(tot_r, 'mm')} MM "
               f"({fmt(tot_r / setor_v['receita'].sum(), 'pct')} do setor) · lucro R$ {fmt(vm['lucro'].sum(), 'mm')} MM · "
               f"{int((vm['lucro'] < 0).sum())} de {len(vm)} com prejuízo. Variação no rank: posições ganhas (+) ou "
               "perdidas (–). Capacidade e receita/capacidade: mediana das empresas do setor com vínculo na ANP.")
    sem_valor = [e for e in monitoradas if e not in vm.index]
    if sem_valor:
        st.caption("Usinas monitoradas sem dado no Valor 1000: " + ", ".join(sem_valor) + ".")
    fonte_tabela(f"{FONTE_VALOR}; {FONTE_ANP}")

# --------------------------------------------------------------------------------------
# Notas sobre os dados e vínculos
# --------------------------------------------------------------------------------------
with st.expander("Fontes e vínculos entre as bases"):
    st.markdown(
        f"- **ANP**: Painel Dinâmico de Produtores de Etanol, com dados declarados pelos agentes no Sistema de "
        f"Informações de Movimentação de Produtos (Simp); capacidades autorizadas de anidro e hidratado por planta e "
        f"mês ({mes_txt(MESES[0])} a {mes_txt(MESES[-1])}).\n"
        f"- **Valor 1000**: edição {info_valor['edicao']}, arquivo `{info_valor['arquivo']}`; receita e lucro em R$ "
        f"milhões; margem = lucro ÷ receita.\n"
        "- **Vínculos**: `mapa_empresas.csv` liga cada empresa do Valor às raízes de CNPJ (8 primeiros dígitos) na ANP. "
        "Empresas da ANP sem vínculo aparecem pela razão social. Vínculos “grupo – conferir” devem ser validados."
    )
    m = mapa.copy()
    cap_raiz = cap_ref.groupby("raiz")[med].sum()
    m["Capacidade no mês (m³/d)"] = [fmt(cap_raiz.get(r, np.nan)) for r in m["raiz"]]
    st.dataframe(m.rename(columns={"empresa": "Empresa", "raiz": "Raiz CNPJ", "razao_anp": "Razão social na ANP",
                                   "vinculo": "Vínculo"}), hide_index=True, width="stretch", height=300)
    sem = valor.loc[valor["setor"].isin(setor_sel) & ~valor["empresa"].isin(mapa["empresa"]), "empresa"].tolist()
    if sem:
        st.caption("Sem vínculo com a ANP (sem capacidade de etanol registrada ou não identificadas): " + ", ".join(sem) + ".")
