"""
Monitor Setorial de Bioenergia
Capacidade autorizada de produção de etanol (ANP) + indicadores financeiros (Valor 1000).

Somente estatística descritiva e comparações: totais, participações, mediana, quartis e posição no setor.

Dados (pasta data/):
  • CSVs da ANP (data/anp/ ou raiz) → Painel Dinâmico de Produtores de Etanol (ANP / Simp); todos os CSVs são somados
  • Planilha do Valor (data/valor/ ou raiz) → Lista Valor 1000 (usa o arquivo mais recente pelo nome)
  • data/mapa_empresas.csv     → vínculo entre a empresa do Valor e a raiz do CNPJ na ANP (editável)
"""
import re
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots

st.set_page_config(page_title="Monitor de Bioenergia", page_icon="🌾", layout="wide")

RAIZ = Path(__file__).parent


def localizar_arquivos():
    """Procura os dados em qualquer pasta do repositório (data/anp, data/ ou a própria raiz).

    • CSV da ANP: qualquer .csv cujo cabeçalho tenha "Capacidade Produção Etanol"
    • Valor 1000: qualquer .xlsx (usa o mais recente pelo nome)
    • Vínculos: o arquivo mapa_empresas.csv
    """
    ignorar = {".git", ".venv", "venv", "__pycache__", ".streamlit"}
    todos = [f for f in RAIZ.rglob("*") if f.is_file() and not (set(f.relative_to(RAIZ).parts) & ignorar)]
    anp, mapa = [], None
    for f in todos:
        if f.suffix.lower() != ".csv":
            continue
        if f.name.lower() == "mapa_empresas.csv":
            mapa = f
            continue
        try:
            cabecalho = f.open(encoding="utf-8-sig").readline()
        except Exception:
            continue
        if "Capacidade Produ" in cabecalho:
            anp.append(f)
    valor = [f for f in todos if f.suffix.lower() == ".xlsx" and not f.name.startswith("~$")]
    return sorted(anp), sorted(valor, key=lambda f: f.name), mapa

# --------------------------------------------------------------------------------------
# Estilo (inspirado no theme_bw do ggplot2)
# --------------------------------------------------------------------------------------
FONTE = "Helvetica, Arial, sans-serif"
TINTA, TINTA_2, TINTA_3 = "#1A1A1A", "#595959", "#8C8C8C"
GRADE, BORDA, FAIXA_FACETA = "#EBEBEB", "#333333", "#D9D9D9"
SETOR = "#BDBDBD"          # empresas do setor
POOL = "#1F3A5F"           # empresas selecionadas
IQR = "rgba(120,120,120,0.16)"

POOL_PADRAO = ["Cocal", "Grupo CMAA", "Uisa", "Usina Caeté", "Usina Batatais", "Usina Santa Fé", "Usina Coruripe"]

MEDIDAS = {
    "soma": ("Anidro + hidratado", "Capacidade autorizada de etanol anidro + hidratado (m³/d)"),
    "hidratado": ("Hidratado", "Capacidade autorizada de etanol hidratado (m³/d)"),
    "anidro": ("Anidro", "Capacidade autorizada de etanol anidro (m³/d)"),
}


# --------------------------------------------------------------------------------------
# Formatação
# --------------------------------------------------------------------------------------
def br(v, casas=0):
    return f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fmt(v, tipo="num"):
    if v is None or (isinstance(v, float) and not np.isfinite(v)) or pd.isna(v):
        return "–"
    if tipo == "pct":
        return br(v * 100, 1) + "%"
    if tipo == "pct_raw":
        return br(v, 1) + "%"
    if tipo == "mm":
        return br(v, 1)
    if tipo == "m3":
        return br(v, 0)
    if tipo == "dec":
        return br(v, 1)
    return br(v, 0)


def fmt_var(v, v0, tipo="pct"):
    """Variação: % para valores, p.p. para participações."""
    if pd.isna(v) or pd.isna(v0):
        return "–"
    if tipo == "pp":
        d = (v - v0) * 100
        return f"{'+' if d >= 0 else ''}{br(d, 1)} p.p."
    if v0 == 0:
        return "–"
    d = (v - v0) / abs(v0) * 100
    return f"{'+' if d >= 0 else ''}{br(d, 1)}%"


def mes_txt(d):
    return f"{d:%m/%Y}"


# --------------------------------------------------------------------------------------
# Carga dos dados
# --------------------------------------------------------------------------------------
@st.cache_data(show_spinner="Carregando dados da ANP…")
def carregar_anp(arquivos):
    if not arquivos:
        raise FileNotFoundError("nenhum CSV da ANP encontrado no repositório (arquivos Etanol_Capacidade_*.csv)")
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
    d["regiao"] = d["regiao"].str.title().str.replace("Centro Oeste", "Centro-Oeste")
    return d


@st.cache_data(show_spinner=False)
def carregar_valor(arquivos):
    if not arquivos:
        raise FileNotFoundError("nenhuma planilha do Valor 1000 (.xlsx) encontrada no repositório")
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
    v["ganho_posicoes"] = v["class_ant"] - v["class_atual"]
    edicao = re.search(r"(20\d\d)", arq.name)
    return v.reset_index(drop=True), {"arquivo": arq.name, "edicao": edicao.group(1) if edicao else "",
                                      "ano_atual": anos[0], "ano_ant": anos[1]}


@st.cache_data(show_spinner=False)
def carregar_mapa(caminho):
    if caminho is None or not Path(caminho).exists():
        return pd.DataFrame(columns=["empresa", "raiz", "razao_anp", "vinculo"])
    m = pd.read_csv(caminho, dtype=str)
    m.columns = ["empresa", "raiz", "razao_anp", "vinculo"]
    m["raiz"] = m["raiz"].str.replace(r"\D", "", regex=True).str.zfill(8)
    m["empresa"] = m["empresa"].str.strip()
    return m.drop_duplicates("raiz", keep="first")


try:
    arq_anp, arq_valor, arq_mapa = localizar_arquivos()
    anp = carregar_anp(tuple(arq_anp))
    valor, info_valor = carregar_valor(tuple(arq_valor))
    mapa = carregar_mapa(arq_mapa)
except Exception as e:
    st.error(
        f"Não consegui ler os dados: {e}.\n\n"
        "Confira se estes arquivos estão no repositório do GitHub (na raiz ou na pasta `data`): "
        "`Etanol_Capacidade_2018-2020.csv`, `Etanol_Capacidade_2021-2026.csv`, "
        "`Valor_Economico_Lista1000_2026.xlsx` e `mapa_empresas.csv`."
    )
    st.stop()
if arq_mapa is None:
    st.warning("Arquivo `mapa_empresas.csv` não encontrado: as empresas do Valor 1000 ficam sem capacidade da ANP.")

# "Empresa" na ANP: nome do Valor quando há vínculo; senão, a razão social mais recente da raiz do CNPJ
nome_raiz = anp.sort_values("data").groupby("raiz")["razao"].last()
nome_raiz = nome_raiz.str.replace(r"\s*-?\s*EM RECUPERA[ÇC][ÃA]O JUDICIAL", " (RJ)", regex=True, case=False).str.strip()
raiz_empresa = dict(zip(mapa["raiz"], mapa["empresa"]))
anp["empresa"] = anp["raiz"].map(raiz_empresa).fillna(anp["raiz"].map(nome_raiz))
anp["vinculada"] = anp["raiz"].isin(raiz_empresa)
MESES = [pd.Timestamp(m) for m in sorted(anp["data"].unique())]

# --------------------------------------------------------------------------------------
# Filtros
# --------------------------------------------------------------------------------------
st.sidebar.title("Monitor de Bioenergia")
setores = sorted(valor["setor"].dropna().unique())
setor_sel = st.sidebar.multiselect("Setor no Valor 1000", setores,
                                   default=["Bioenergia"] if "Bioenergia" in setores else setores[:1])
valor_s = valor[valor["setor"].isin(setor_sel)].copy()
emp_disp = valor_s.sort_values("receita", ascending=False)["empresa"].tolist()
pool = st.sidebar.multiselect("Empresas selecionadas", emp_disp,
                              default=[e for e in POOL_PADRAO if e in emp_disp])

st.sidebar.markdown("---")
mes_ref = st.sidebar.selectbox("Mês de referência (ANP)", MESES[::-1], format_func=mes_txt, index=0)
opcoes_comp = [m for m in MESES if m < mes_ref][::-1]
idx12 = next((i for i, m in enumerate(opcoes_comp)
              if pd.Timestamp(m) <= pd.Timestamp(mes_ref) - pd.DateOffset(months=12)), 0)
mes_comp = st.sidebar.selectbox("Comparar com", opcoes_comp, format_func=mes_txt, index=idx12) if opcoes_comp else None
med = st.sidebar.radio("Medida de capacidade", list(MEDIDAS), format_func=lambda k: MEDIDAS[k][0], index=0)
st.sidebar.caption(
    "A ANP autoriza separadamente a capacidade de anidro e a de hidratado. A soma indica a capacidade autorizada "
    "total, não a produção simultânea possível."
)

ROT_MED = MEDIDAS[med][1]
cap_ref = anp[anp["data"] == mes_ref]
cap_comp = anp[anp["data"] == mes_comp] if mes_comp is not None else anp.iloc[0:0]


def por_empresa(d):
    g = d.groupby("empresa").agg(cap=(med, "sum"), plantas=("cnpj", "nunique"),
                                 ufs=("uf", lambda x: ", ".join(sorted(set(x)))))
    return g[g["cap"] > 0].sort_values("cap", ascending=False)


emp_ref, emp_comp = por_empresa(cap_ref), por_empresa(cap_comp)
total_ref, total_comp = cap_ref[med].sum(), cap_comp[med].sum()
pool_set = set(pool)


# --------------------------------------------------------------------------------------
# Tema e componentes gráficos
# --------------------------------------------------------------------------------------
EIXO_BW = dict(showgrid=True, gridcolor=GRADE, gridwidth=0.8, zeroline=False, showline=True, linecolor=BORDA,
               linewidth=1, mirror=True, ticks="outside", ticklen=4, tickcolor=BORDA,
               tickfont=dict(size=11, color=TINTA_2), title_font=dict(size=12.5, color=TINTA))


def tema_bw(fig, altura, titulo=None, subtitulo=None, legenda=False, fonte="", margem=None):
    m = dict(l=70, r=30, t=85 if titulo else 25, b=110 if legenda else 80 if fonte else 45)
    m.update(margem or {})
    area = max(altura - m["t"] - m["b"], 100)
    fig.update_layout(
        template="none", height=altura, separators=",.", paper_bgcolor="white", plot_bgcolor="white",
        font=dict(family=FONTE, size=12, color=TINTA), margin=m, showlegend=legenda,
        legend=dict(orientation="h", x=0, xanchor="left", y=-62 / area, yanchor="top", title=None,
                    font=dict(size=11.5), itemsizing="constant"),
        hoverlabel=dict(bgcolor="white", bordercolor="#BFBFBF", font=dict(family=FONTE, size=12, color=TINTA)),
    )
    if titulo:
        sub = (f"<br><span style='font-size:12.5px;color:{TINTA_2};font-weight:normal'>{subtitulo}</span>"
               if subtitulo else "")
        fig.update_layout(title=dict(text=f"<b>{titulo}</b>{sub}", x=0, xref="paper", xanchor="left",
                                     y=1 - 18 / altura, yanchor="top", font=dict(size=15.5, weight=400)))
    fig.update_xaxes(**EIXO_BW)
    fig.update_yaxes(**EIXO_BW)
    if fonte:
        fig.add_annotation(xref="paper", yref="paper", x=1, y=0, yshift=-m["b"] + 12, xanchor="right",
                           yanchor="bottom", showarrow=False, text=f"Fonte: {fonte}",
                           font=dict(size=10, color=TINTA_3))
    return fig


def faixas_faceta(fig, titulos, altura_px, alt_faixa=20):
    """Cabeçalhos cinza das facetas (strip do facet_wrap)."""
    h = alt_faixa / altura_px
    for i, t in enumerate(titulos, start=1):
        sx = "" if i == 1 else str(i)
        xd, yd = fig.layout[f"xaxis{sx}"].domain, fig.layout[f"yaxis{sx}"].domain
        fig.add_shape(type="rect", xref="paper", yref="paper", x0=xd[0], x1=xd[1], y0=yd[1], y1=yd[1] + h,
                      fillcolor=FAIXA_FACETA, line=dict(color=BORDA, width=1), layer="above")
        fig.add_annotation(xref="paper", yref="paper", x=(xd[0] + xd[1]) / 2, y=yd[1] + h / 2, text=t,
                           showarrow=False, font=dict(size=11.5, color=TINTA), xanchor="center", yanchor="middle")


_n = iter(range(10_000))


def mostrar(fig):
    st.plotly_chart(fig, width="stretch", key=f"g{next(_n)}",
                    config={"displaylogo": False, "toImageButtonOptions": {"format": "png", "scale": 2}})


def resumo(s):
    s = pd.Series(s).dropna()
    if s.empty:
        return dict(n=0, q1=np.nan, med=np.nan, q3=np.nan, mn=np.nan, mx=np.nan)
    return dict(n=len(s), q1=s.quantile(.25), med=s.median(), q3=s.quantile(.75), mn=s.min(), mx=s.max())


def faixa_exibicao(s, log=False):
    """Escala do eixo: dados até 3 IQR além dos quartis; pontos além disso ficam na borda (▸/◂)."""
    s = pd.Series(s).dropna()
    if log:
        s = s[s > 0]
        return (s.min() / 1.4, s.max() * 1.4) if len(s) else (1, 10)
    r = resumo(s)
    iqr = r["q3"] - r["q1"]
    lo, hi = max(r["mn"], r["q1"] - 3 * iqr), min(r["mx"], r["q3"] + 3 * iqr)
    if hi <= lo:
        lo, hi = r["mn"], r["mx"]
    pad = (hi - lo) * 0.08 or abs(hi) * 0.1 or 1
    return lo - pad, hi + pad


def ticks_log(lo, hi):
    """Marcas 1-2-5 em eixo log (como scale_x_log10 com quebras legíveis)."""
    vals = [m * 10 ** e for e in range(int(np.floor(np.log10(lo))), int(np.ceil(np.log10(hi))) + 1) for m in (1, 2, 5)]
    vals = [v for v in vals if lo <= v <= hi]
    return dict(type="log", tickvals=vals, ticktext=[br(v) for v in vals])


def posicao(v, s, maior_primeiro=True):
    s = pd.Series(s).dropna()
    if pd.isna(v) or s.empty:
        return "–"
    pos = int((s > v).sum()) + 1 if maior_primeiro else int((s < v).sum()) + 1
    return f"{pos}º de {len(s)}"


def quartil(v, s):
    r = resumo(s)
    if pd.isna(v) or r["n"] < 2:
        return "–"
    if v < r["q1"]:
        return "abaixo do 1º quartil"
    if v > r["q3"]:
        return "acima do 3º quartil"
    return "entre 1º quartil e mediana" if v < r["med"] else "entre mediana e 3º quartil"


# --------------------------------------------------------------------------------------
# Tabela de indicadores por empresa (Valor + ANP)
# --------------------------------------------------------------------------------------
cap_emp = emp_ref["cap"]
cap_emp_ant = emp_comp["cap"]
v_ind = valor_s.set_index("empresa").copy()
v_ind["cap"] = cap_emp.reindex(v_ind.index)
v_ind["cap_ant"] = cap_emp_ant.reindex(v_ind.index)
v_ind["var_cap"] = ((v_ind["cap"] / v_ind["cap_ant"] - 1) * 100).where(v_ind["cap_ant"] > 0)
v_ind["part"] = v_ind["cap"] / total_ref if total_ref else np.nan
v_ind["plantas"] = emp_ref["plantas"].reindex(v_ind.index)
v_ind["ufs"] = emp_ref["ufs"].reindex(v_ind.index)
v_ind["rec_cap"] = (v_ind["receita"] * 1000 / v_ind["cap"]).where(v_ind["cap"] > 0)

# Indicadores comparáveis: chave -> (rótulo, formato, base de comparação do setor, escala log)
INDICADORES = {
    "receita": ("Receita líquida (R$ MM)", "mm", "valor", True),
    "var_receita": ("Variação da receita (%)", "pct_raw", "valor", False),
    "lucro": ("Lucro líquido (R$ MM)", "mm", "valor", False),
    "var_lucro": ("Variação do lucro (%)", "pct_raw", "valor", False),
    "margem": ("Margem líquida (%)", "pct", "valor", False),
    "cap": (f"Capacidade – {MEDIDAS[med][0].lower()} (m³/d)", "m3", "anp", True),
    "var_cap": (f"Variação da capacidade vs {mes_txt(mes_comp) if mes_comp is not None else '—'} (%)",
                "pct_raw", "anp", False),
    "rec_cap": ("Receita por capacidade (R$ mil por m³/d)", "dec", "valor_cap", False),
}


def serie_setor(k):
    """Distribuição do setor usada como referência para cada indicador."""
    base = INDICADORES[k][2]
    if base == "valor":
        return v_ind[k]
    if base == "valor_cap":
        return v_ind[k].dropna()
    # capacidade: todas as empresas com capacidade autorizada na ANP
    if k == "cap":
        return emp_ref["cap"]
    if k == "var_cap":
        e = emp_ref[["cap"]].join(emp_comp[["cap"]].rename(columns={"cap": "ant"}), how="inner")
        return ((e["cap"] / e["ant"] - 1) * 100).where(e["ant"] > 0)
    return pd.Series(dtype=float)


def base_txt(k):
    return {"valor": f"empresas do Valor 1000 ({', '.join(setor_sel)})",
            "valor_cap": "empresas do Valor 1000 com capacidade na ANP",
            "anp": "todas as empresas com capacidade autorizada na ANP"}[INDICADORES[k][2]]


# --------------------------------------------------------------------------------------
# Cabeçalho
# --------------------------------------------------------------------------------------
st.title("Monitor Setorial de Bioenergia")
st.caption(
    f"Capacidade: ANP, {mes_txt(mes_ref)}" + (f" vs {mes_txt(mes_comp)}" if mes_comp is not None else "")
    + f" · Indicadores: Valor 1000 {info_valor['edicao']} (exercício {info_valor['ano_atual']}) · "
    + f"{len(pool)} empresa(s) selecionada(s)"
)

aba_setor, aba_pool, aba_dados = st.tabs(["Visão setorial", "Empresas selecionadas", "Dados e vínculos"])

# ======================================================================================
# 1. VISÃO SETORIAL
# ======================================================================================
with aba_setor:
    pool_ref = emp_ref[emp_ref.index.isin(pool_set)]["cap"].sum()
    pool_comp = emp_comp[emp_comp.index.isin(pool_set)]["cap"].sum()
    part_ref = pool_ref / total_ref if total_ref else np.nan
    part_comp = pool_comp / total_comp if total_comp else np.nan

    st.markdown(f"##### Capacidade autorizada de etanol · {mes_txt(mes_ref)}")
    c = st.columns(5)
    vs = f" vs {mes_txt(mes_comp)}" if mes_comp is not None else ""
    c[0].metric(f"Setor ({MEDIDAS[med][0].lower()}, m³/d)", fmt(total_ref, "m3"),
                None if mes_comp is None else fmt_var(total_ref, total_comp) + vs, delta_color="off")
    c[1].metric("Plantas autorizadas", fmt(cap_ref["cnpj"].nunique()),
                None if mes_comp is None else f"{cap_ref['cnpj'].nunique() - cap_comp['cnpj'].nunique():+d}{vs}",
                delta_color="off")
    c[2].metric("Empresas (raiz do CNPJ ou grupo vinculado)", fmt(len(emp_ref)))
    c[3].metric("Selecionadas (m³/d)", fmt(pool_ref, "m3"),
                None if mes_comp is None else fmt_var(pool_ref, pool_comp) + vs, delta_color="off")
    c[4].metric("Participação das selecionadas", fmt(part_ref, "pct"),
                None if mes_comp is None else fmt_var(part_ref, part_comp, "pp") + vs, delta_color="off")

    # --- Evolução: setor e participação das selecionadas ------------------------------------------
    serie = anp.groupby("data")[med].sum()
    serie_pool = anp[anp["empresa"].isin(pool_set)].groupby("data")[med].sum().reindex(serie.index).fillna(0)
    part = serie_pool / serie
    altura = 520
    fig = make_subplots(rows=2, cols=1, shared_xaxes=True, vertical_spacing=0.12, row_heights=[0.55, 0.45])
    fig.add_scatter(x=serie.index, y=serie.values, mode="lines", line=dict(color=TINTA, width=1.6), row=1, col=1,
                    customdata=[fmt(v, "m3") for v in serie.values], showlegend=False,
                    hovertemplate="%{x|%m/%Y}: %{customdata} m³/d<extra></extra>")
    fig.add_scatter(x=part.index, y=part.values, mode="lines", line=dict(color=POOL, width=1.6), row=2, col=1,
                    customdata=[fmt(v, "pct") for v in part.values], showlegend=False,
                    hovertemplate="%{x|%m/%Y}: %{customdata}<extra></extra>")
    for r in (1, 2):
        fig.add_vline(x=mes_ref, line=dict(color=TINTA_3, width=0.8, dash="dash"), row=r, col=1)
    tema_bw(fig, altura, "Evolução mensal da capacidade autorizada",
            f"{ROT_MED} · tracejado: mês de referência", fonte="ANP – Painel Dinâmico de Produtores de Etanol",
            margem=dict(t=105))
    fig.update_yaxes(tickformat=",.0f", row=1, col=1)
    fig.update_yaxes(tickformat=".1%", row=2, col=1)
    fig.update_xaxes(tickformat="%Y", dtick="M12")
    faixas_faceta(fig, ["Setor (m³/d)", "Participação das selecionadas no setor"], altura)
    mostrar(fig)
    n_ini = anp[anp["data"] == MESES[0]]["cnpj"].nunique()
    st.caption(f"O primeiro mês da série ({mes_txt(MESES[0])}) tem {n_ini} plantas, contra "
               f"{cap_ref['cnpj'].nunique()} em {mes_txt(mes_ref)}. Parte do crescimento inicial reflete a ampliação do "
               "cadastro na ANP, e não necessariamente novas plantas.")

    # --- UF e concentração ----------------------------------------------------------------
    c1, c2 = st.columns(2)
    with c1:
        uf = cap_ref.groupby("uf")[med].sum().sort_values()
        uf = uf[uf > 0]
        uf_pool = cap_ref[cap_ref["empresa"].isin(pool_set)].groupby("uf")[med].sum().reindex(uf.index).fillna(0)
        fig = go.Figure()
        fig.add_bar(y=uf.index, x=uf.values, orientation="h", name="Setor", marker_color=SETOR,
                    customdata=[fmt(v, "m3") for v in uf.values], hovertemplate="%{y}: %{customdata} m³/d<extra></extra>")
        fig.add_bar(y=uf.index, x=uf_pool.values, orientation="h", name="Selecionadas", marker_color=POOL, width=0.45,
                    customdata=[fmt(v, "m3") for v in uf_pool.values],
                    hovertemplate="%{y} · selecionadas: %{customdata} m³/d<extra></extra>")
        for u_, v_ in uf.items():
            fig.add_annotation(x=v_, y=u_, text=f" {fmt(v_ / total_ref, 'pct')}", showarrow=False, xanchor="left",
                               font=dict(size=10.5, color=TINTA_2))
        fig.update_layout(barmode="overlay", bargap=0.3)
        tema_bw(fig, 120 + 26 * len(uf), "Capacidade por estado", f"{mes_txt(mes_ref)} · % = participação do estado no setor",
                legenda=True, margem=dict(r=60, l=130))
        fig.update_xaxes(tickformat=",.0f", range=[0, uf.max() * 1.15])
        mostrar(fig)
    with c2:
        top = emp_ref.head(20).iloc[::-1]
        share = emp_ref["cap"] / total_ref
        cr4, cr10 = share.head(4).sum(), share.head(10).sum()
        hhi = ((share * 100) ** 2).sum()
        fig = go.Figure()
        fig.add_bar(y=top.index, x=top["cap"], orientation="h", showlegend=False,
                    marker_color=[POOL if e in pool_set else SETOR for e in top.index],
                    customdata=[[fmt(v, "m3"), fmt(v / total_ref, "pct"), p] for v, p in zip(top["cap"], top["plantas"])],
                    hovertemplate="%{y}<br>%{customdata[0]} m³/d · %{customdata[1]} do setor · %{customdata[2]} planta(s)<extra></extra>")
        for e_, v_ in top["cap"].items():
            fig.add_annotation(x=v_, y=e_, text=f" {fmt(v_ / total_ref, 'pct')}", showarrow=False, xanchor="left",
                               font=dict(size=10.5, color=TINTA_2))
        tema_bw(fig, 120 + 26 * len(top), "20 maiores empresas por capacidade",
                f"CR4 = {fmt(cr4, 'pct')} · CR10 = {fmt(cr10, 'pct')} · HHI = {br(hhi, 0)} · azul: selecionadas",
                margem=dict(r=60, l=230))
        fig.update_xaxes(tickformat=",.0f", range=[0, top["cap"].max() * 1.18])
        fig.update_yaxes(tickfont=dict(size=10.5, color=TINTA),
                         ticktext=[f"<b>{e}</b>" if e in pool_set else e for e in top.index], tickvals=list(top.index))
        mostrar(fig)
    st.caption("CR4 e CR10: participação somada das 4 e das 10 maiores empresas. HHI: soma dos quadrados das "
               "participações (0 a 10.000). Empresas sem vínculo com o Valor 1000 aparecem pela raiz do CNPJ.")

    # --- Porte das plantas -----------------------------------------------------------------
    plantas = cap_ref[cap_ref[med] > 0]
    pl_pool = plantas[plantas["empresa"].isin(pool_set)]
    r = resumo(plantas[med])
    fig = go.Figure()
    fig.add_histogram(x=plantas[med], nbinsx=40, marker=dict(color=SETOR, line=dict(color="white", width=0.8)),
                      name="Plantas do setor", hovertemplate="%{x} m³/d: %{y} planta(s)<extra></extra>")
    if not pl_pool.empty:
        fig.add_scatter(x=pl_pool[med], y=[-1.2] * len(pl_pool), mode="markers", name="Plantas das selecionadas",
                        marker=dict(symbol="line-ns", size=14, line=dict(color=POOL, width=2)),
                        customdata=pl_pool[["empresa", "municipio", "uf"]].values,
                        hovertemplate="%{customdata[0]} · %{customdata[1]}/%{customdata[2]}: %{x:,.0f} m³/d<extra></extra>")
    fig.add_vline(x=r["med"], line=dict(color=TINTA_2, width=1, dash="dash"),
                  annotation_text=f"mediana {fmt(r['med'], 'm3')}", annotation_position="top right",
                  annotation_font=dict(size=10.5, color=TINTA_2))
    tema_bw(fig, 400, "Porte das plantas", f"{ROT_MED} por planta · {mes_txt(mes_ref)} · "
            f"{r['n']} plantas · Q1 {fmt(r['q1'], 'm3')} · Q3 {fmt(r['q3'], 'm3')}", legenda=True)
    fig.update_xaxes(title_text="m³/d por planta", tickformat=",.0f")
    fig.update_yaxes(title_text="Número de plantas", rangemode="tozero")
    fig.update_layout(bargap=0.05)
    mostrar(fig)

    # --- Valor 1000: distribuições --------------------------------------------------------
    st.divider()
    st.markdown(f"##### Indicadores financeiros · Valor 1000 {info_valor['edicao']} · {', '.join(setor_sel)}")
    rv = resumo(valor_s["receita"])
    c = st.columns(5)
    c[0].metric("Empresas na lista", fmt(len(valor_s)))
    c[1].metric("Receita somada (R$ MM)", fmt(valor_s["receita"].sum(), "mm"))
    c[2].metric("Receita mediana (R$ MM)", fmt(rv["med"], "mm"))
    c[3].metric("Margem líquida mediana", fmt(valor_s["margem"].median(), "pct"))
    rec_pool = valor_s[valor_s["empresa"].isin(pool_set)]["receita"].sum()
    c[4].metric("Participação das selecionadas na receita", fmt(rec_pool / valor_s["receita"].sum(), "pct")
                if valor_s["receita"].sum() else "–")

    inds = ["receita", "var_receita", "margem", "var_lucro"]
    ncol, nrow = 2, 2
    altura = 560
    fig = make_subplots(rows=nrow, cols=ncol, horizontal_spacing=0.06, vertical_spacing=0.24)
    for i, k in enumerate(inds):
        rr, cc = i // ncol + 1, i % ncol + 1
        lab, tp, _, log = INDICADORES[k]
        s = v_ind[k].dropna()
        if log:
            s = s[s > 0]
        r = resumo(s)
        lo, hi = faixa_exibicao(s, log)
        fig.add_vrect(x0=r["q1"], x1=r["q3"], fillcolor=IQR, line_width=0, layer="below", row=rr, col=cc)
        fig.add_vline(x=r["med"], line=dict(color=TINTA_2, width=1, dash="dash"), layer="below", row=rr, col=cc)
        xs = s.clip(lo, hi) if not log else s
        simb = ["triangle-right" if v > hi else "triangle-left" if v < lo else "circle" for v in s]
        em_pool = np.array([e in pool_set for e in s.index])
        rng = np.random.default_rng(7)
        jit = np.where(em_pool, 0.42 + rng.uniform(-0.08, 0.08, len(s)), rng.uniform(-0.6, 0.05, len(s)))
        for grupo_, cor_, tam_, nome_ in ((~em_pool, SETOR, 7, "Setor"), (em_pool, POOL, 10, "Selecionadas")):
            if not grupo_.any():
                continue
            fig.add_scatter(
                x=xs.values[grupo_], y=jit[grupo_], mode="markers", row=rr, col=cc, name=nome_,
                showlegend=(i == 0),
                marker=dict(size=tam_, color=cor_, symbol=list(np.array(simb)[grupo_]),
                            line=dict(color="white", width=0.8)),
                customdata=[[e, fmt(v, tp), quartil(v, s)] for e, v in s[grupo_].items()],
                hovertemplate="<b>%{customdata[0]}</b><br>%{customdata[1]}<br>%{customdata[2]}<extra></extra>",
            )
        eixo = ticks_log(lo, hi) if log else (
            dict(tickformat=".0%") if tp == "pct" else dict(ticksuffix="%", tickformat=",.0f"))
        fig.update_xaxes(range=[np.log10(lo), np.log10(hi)] if log else [lo, hi], row=rr, col=cc, **eixo)
        fig.update_yaxes(range=[-0.8, 0.7], showticklabels=False, ticks="", showgrid=False, row=rr, col=cc)
    tema_bw(fig, altura, "Distribuição das empresas do setor",
            "Linha de baixo: setor · linha de cima: selecionadas · faixa: 1º a 3º quartil · tracejado: mediana · "
            "▸◂ valor além da escala (passe o mouse para ver nomes e valores)",
            fonte=f"Valor 1000 {info_valor['edicao']}", legenda=True, margem=dict(t=115))
    faixas_faceta(fig, [INDICADORES[k][0] + (" · escala log" if INDICADORES[k][3] else "") for k in inds], altura)
    mostrar(fig)

    tab = []
    for k in ["receita", "var_receita", "lucro", "var_lucro", "margem"]:
        lab, tp, _, _ = INDICADORES[k]
        rs, rp = resumo(v_ind[k]), resumo(v_ind.loc[v_ind.index.isin(pool_set), k])
        tab.append({"Indicador": lab, "n setor": rs["n"], "Mín": fmt(rs["mn"], tp), "1º quartil": fmt(rs["q1"], tp),
                    "Mediana setor": fmt(rs["med"], tp), "3º quartil": fmt(rs["q3"], tp), "Máx": fmt(rs["mx"], tp),
                    "Mediana selecionadas": fmt(rp["med"], tp),
                    "Selecionadas acima da mediana do setor": f"{int((v_ind.loc[v_ind.index.isin(pool_set), k] > rs['med']).sum())} de {rp['n']}"})
    st.dataframe(pd.DataFrame(tab), hide_index=True, width="stretch")

# ======================================================================================
# 2. MEU POOL
# ======================================================================================
with aba_pool:
    if not pool:
        st.info("Escolha as empresas na barra lateral.")
    else:
        p = v_ind.loc[[e for e in pool if e in v_ind.index]]
        st.markdown(f"##### Resumo das empresas selecionadas · capacidade em {mes_txt(mes_ref)}")
        resumo_tab = pd.DataFrame({
            "Empresa": p.index,
            "Sede": p["sede"],
            f"Ranking {info_valor['ano_atual']}": [fmt(v) + "º" if pd.notna(v) else "–" for v in p["class_atual"]],
            f"Ranking {info_valor['ano_ant']}": [fmt(v) + "º" if pd.notna(v) else "–" for v in p["class_ant"]],
            "Receita (R$ MM)": [fmt(v, "mm") for v in p["receita"]],
            "Var. receita": [fmt(v, "pct_raw") for v in p["var_receita"]],
            "Lucro (R$ MM)": [fmt(v, "mm") for v in p["lucro"]],
            "Var. lucro": [fmt(v, "pct_raw") for v in p["var_lucro"]],
            "Margem": [fmt(v, "pct") for v in p["margem"]],
            "Capacidade (m³/d)": [fmt(v, "m3") for v in p["cap"]],
            "Var. capacidade": [fmt(v, "pct_raw") for v in p["var_cap"]],
            "Part. no setor": [fmt(v, "pct") for v in p["part"]],
            "Plantas": [fmt(v) for v in p["plantas"]],
            "UFs": p["ufs"].fillna("–"),
        }).reset_index(drop=True)
        st.dataframe(resumo_tab, hide_index=True, width="stretch")
        st.caption(f"Variação da capacidade: {mes_txt(mes_ref)} vs {mes_txt(mes_comp) if mes_comp is not None else '—'}. "
                   "Empresas sem vínculo na ANP aparecem com “–” na capacidade (ver aba Dados e vínculos).")

        # --- Selecionadas × setor: um indicador ----------------------------------------------------
        st.divider()
        k = st.selectbox("Comparar as empresas com o setor em", list(INDICADORES), format_func=lambda x: INDICADORES[x][0],
                         index=0, key="ind_pool")
        lab, tp, _, log = INDICADORES[k]
        s_setor = serie_setor(k).dropna()
        if log:
            s_setor = s_setor[s_setor > 0]
        d = p[[k]].dropna()
        if log:
            d = d[d[k] > 0]
        if d.empty or s_setor.empty:
            st.info("Sem dados suficientes para esse indicador.")
        else:
            r = resumo(s_setor)
            d = d.sort_values(k)
            lo, hi = faixa_exibicao(pd.concat([s_setor, d[k]]), log)
            fig = go.Figure()
            fig.add_vrect(x0=r["q1"], x1=r["q3"], fillcolor=IQR, line_width=0, layer="below")
            fig.add_vline(x=r["med"], line=dict(color=TINTA_2, width=1, dash="dash"), layer="below")
            xs = d[k].clip(lo, hi) if not log else d[k]
            fig.add_scatter(
                x=xs, y=d.index, mode="markers", showlegend=False,
                marker=dict(size=11, color=POOL, line=dict(color="white", width=1),
                            symbol=["triangle-right" if v > hi else "triangle-left" if v < lo else "circle" for v in d[k]]),
                customdata=[[fmt(v, tp), quartil(v, s_setor)] for v in d[k]],
                hovertemplate="<b>%{y}</b><br>%{customdata[0]}<br>%{customdata[1]} do setor<extra></extra>",
            )
            for e, v in d[k].items():
                fig.add_annotation(x=1.01, xref="paper", y=e, yref="y", xanchor="left", showarrow=False,
                                   text=f"<b>{fmt(v, tp)}</b>  <span style='color:{TINTA_3}'>{posicao(v, s_setor)}</span>",
                                   font=dict(size=11, color=TINTA))
            tema_bw(fig, 150 + 42 * len(d), lab,
                    f"Faixa cinza: 1º a 3º quartil do setor · tracejado: mediana do setor ({fmt(r['med'], tp)}) · "
                    f"n setor = {r['n']}", margem=dict(r=190, l=200))
            eixo = ticks_log(lo, hi) if log else (
                dict(tickformat=".0%") if tp == "pct" else dict(ticksuffix="%") if tp == "pct_raw" else dict(tickformat=",.0f"))
            fig.update_xaxes(range=[np.log10(lo), np.log10(hi)] if log else [lo, hi], **eixo)
            fig.update_yaxes(tickfont=dict(size=12, color=TINTA))
            mostrar(fig)
            st.caption(f"Referência do setor: {base_txt(k)}. Posição: ordem do maior para o menor valor. "
                       "▸◂ = valor além da escala do gráfico.")

        # --- Posição das selecionadas em todos os indicadores ----------------------------------------
        st.markdown("##### Posição de cada empresa no setor")
        linhas = []
        for e in p.index:
            linha = {"Empresa": e}
            for k2, (lab2, tp2, _, _) in INDICADORES.items():
                linha[lab2] = quartil(p.at[e, k2], serie_setor(k2))
            linhas.append(linha)
        st.dataframe(pd.DataFrame(linhas), hide_index=True, width="stretch")
        st.caption("Posição pelos quartis da distribuição do setor em cada indicador (mesmas referências do gráfico acima).")

        # --- Evolução da capacidade de cada empresa ------------------------------------------
        st.divider()
        com_cap = [e for e in p.index if (anp["empresa"] == e).any()]
        if com_cap:
            ncol = 3
            nrow = int(np.ceil(len(com_cap) / ncol))
            altura = 210 * nrow + 140
            fig = make_subplots(rows=nrow, cols=ncol, horizontal_spacing=0.07, vertical_spacing=0.32 / nrow * 1.4)
            for i, e in enumerate(com_cap):
                rr, cc = i // ncol + 1, i % ncol + 1
                s = anp[anp["empresa"] == e].groupby("data")[med].sum().reindex(MESES).fillna(0)
                fig.add_scatter(x=s.index, y=s.values, mode="lines", line=dict(color=POOL, width=1.6), showlegend=False,
                                row=rr, col=cc, customdata=[fmt(v, "m3") for v in s.values],
                                hovertemplate=f"{e} · %{{x|%m/%Y}}: %{{customdata}} m³/d<extra></extra>")
                fig.add_vline(x=mes_ref, line=dict(color=TINTA_3, width=0.8, dash="dash"), row=rr, col=cc)
                fig.update_yaxes(tickformat=",.0f", rangemode="tozero", row=rr, col=cc)
                fig.update_xaxes(tickformat="%Y", dtick="M24", row=rr, col=cc)
            tema_bw(fig, altura, "Evolução da capacidade autorizada por empresa", f"{ROT_MED} · escala própria em cada painel",
                    fonte="ANP – Painel Dinâmico de Produtores de Etanol", margem=dict(t=115))
            faixas_faceta(fig, com_cap, altura)
            mostrar(fig)

        # --- Plantas das selecionadas -----------------------------------------------------------------
        st.markdown(f"##### Plantas das empresas selecionadas na ANP · {mes_txt(mes_ref)}")
        pl = cap_ref[cap_ref["empresa"].isin(pool_set)].sort_values(["empresa", "uf", "municipio"])
        if pl.empty:
            st.info("Nenhuma planta das empresas selecionadas no mês de referência.")
        else:
            st.dataframe(pd.DataFrame({
                "Empresa": pl["empresa"], "Razão social (ANP)": pl["razao"], "CNPJ": pl["cnpj"],
                "Município": pl["municipio"].str.title(), "UF": pl["uf"],
                "Anidro (m³/d)": [fmt(v, "m3") for v in pl["anidro"]],
                "Hidratado (m³/d)": [fmt(v, "m3") for v in pl["hidratado"]],
            }), hide_index=True, width="stretch")

# ======================================================================================
# 3. DADOS E VÍNCULOS
# ======================================================================================
with aba_dados:
    st.markdown(
        "**Fontes**\n\n"
        f"- **Capacidade**: ANP – Painel Dinâmico de Produtores de Etanol, com dados declarados pelos agentes no "
        f"Sistema de Informações de Movimentação de Produtos (Simp). Capacidades autorizadas de etanol anidro e "
        f"hidratado por planta e mês, de {mes_txt(MESES[0])} a {mes_txt(MESES[-1])}.\n"
        f"- **Indicadores financeiros**: Valor 1000, edição {info_valor['edicao']} (exercício {info_valor['ano_atual']}; "
        f"arquivo `{info_valor['arquivo']}`). Receita e lucro em R$ milhões; margem = lucro ÷ receita.\n"
        "- **Vínculo entre as bases**: `data/mapa_empresas.csv` liga cada empresa do Valor às raízes de CNPJ "
        "(8 primeiros dígitos) na ANP. Vínculos marcados como “grupo – conferir” foram feitos pelo grupo econômico "
        "e devem ser validados."
    )

    st.markdown("##### Vínculos Valor 1000 ↔ ANP")
    m = mapa.copy()
    cap_raiz = cap_ref.groupby("raiz")[med].sum()
    m["Capacidade no mês (m³/d)"] = [fmt(cap_raiz.get(r, np.nan), "m3") for r in m["raiz"]]
    so_conferir = st.toggle("Mostrar só vínculos a conferir", value=False)
    if so_conferir:
        m = m[m["vinculo"].str.contains("conferir", na=False)]
    st.dataframe(m.rename(columns={"empresa": "Empresa (Valor 1000)", "raiz": "Raiz CNPJ",
                                   "razao_anp": "Razão social na ANP", "vinculo": "Vínculo"}),
                 hide_index=True, width="stretch")

    sem = valor_s[~valor_s["empresa"].isin(mapa["empresa"])]["empresa"].tolist()
    if sem:
        st.caption("Empresas do Valor 1000 sem vínculo na ANP (sem capacidade de etanol registrada ou não "
                   "identificadas): " + ", ".join(sem) + ".")

    st.markdown("##### Maiores empresas da ANP sem vínculo com o Valor 1000")
    nv = emp_ref[~emp_ref.index.isin(mapa["empresa"])].head(15)
    st.dataframe(pd.DataFrame({"Empresa (ANP)": nv.index, "Capacidade (m³/d)": [fmt(v, "m3") for v in nv["cap"]],
                               "Part. no setor": [fmt(v / total_ref, "pct") for v in nv["cap"]],
                               "Plantas": nv["plantas"], "UFs": nv["ufs"]}), hide_index=True, width="stretch")
    st.caption("Para incluir um vínculo, acrescente uma linha em `data/mapa_empresas.csv` com o nome da empresa "
               "exatamente como no Valor 1000 e a raiz do CNPJ (8 dígitos).")

    c1, c2 = st.columns(2)
    c1.download_button("Baixar capacidade do mês (CSV)",
                       cap_ref.drop(columns=["data"]).to_csv(index=False, sep=";").encode("utf-8-sig"),
                       f"anp_capacidade_{mes_ref:%Y_%m}.csv", "text/csv")
    c2.download_button("Baixar indicadores das empresas (CSV)",
                       v_ind.reset_index().to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                       "indicadores_empresas.csv", "text/csv")
