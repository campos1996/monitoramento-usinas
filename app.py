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
# Elementos de relatório: numeração de gráficos/tabelas, destaques e cores adicionais
# --------------------------------------------------------------------------------------
CORES_REGIAO = ["#1F3A5F", "#4D7A9C", "#8FB3CC", "#BDBDBD", "#E3E3E3"]
AUMENTO, REDUCAO, TOTAL = "#1F3A5F", "#A8423F", "#8C8C8C"
FONTE_ANP = "ANP – Painel Dinâmico de Produtores de Etanol (Simp)"
FONTE_VALOR = f"Valor 1000 {info_valor['edicao']}"


class Numeracao:
    """Numera gráficos e tabelas na ordem em que aparecem, como nos relatórios setoriais."""

    def __init__(self):
        self.g = 0
        self.t = 0

    def grafico(self, texto):
        self.g += 1
        return f"Gráfico {self.g} · {texto}"

    def tabela(self, texto):
        self.t += 1
        return f"Tabela {self.t} · {texto}"


num = Numeracao()


def destaques(itens, titulo="Destaques"):
    """Caixa de destaques com frases geradas a partir dos dados."""
    corpo = "".join(f"<li style='margin-bottom:4px'>{i}</li>" for i in itens if i)
    st.markdown(
        f"<div style='border-left:3px solid {POOL};background:#F6F7F9;padding:12px 18px;margin:6px 0 18px 0'>"
        f"<div style='font-weight:600;font-size:14px;margin-bottom:6px;color:{TINTA}'>{titulo}</div>"
        f"<ul style='margin:0;padding-left:18px;font-size:13.5px;color:{TINTA}'>{corpo}</ul></div>",
        unsafe_allow_html=True,
    )


def titulo_tabela(texto, nota=None):
    st.markdown(f"<div style='font-weight:600;font-size:15px;margin-top:8px;color:{TINTA}'>{num.tabela(texto)}</div>"
                + (f"<div style='font-size:12.5px;color:{TINTA_2};margin-bottom:4px'>{nota}</div>" if nota else ""),
                unsafe_allow_html=True)


def fonte_tabela(texto):
    st.markdown(f"<div style='font-size:11px;color:{TINTA_3};text-align:right;margin-top:-6px'>Fonte: {texto}</div>",
                unsafe_allow_html=True)


def rotulos_sem_sobreposicao(px, py, textos, largura=620, altura=360):
    """Escolhe o deslocamento (em pixels) de cada rótulo evitando pontos e outros rótulos (ideia do ggrepel)."""
    cand = [(0, -14), (0, 14), (26, -10), (-26, -10), (26, 10), (-26, 10), (40, 0), (-40, 0),
            (0, -28), (0, 28), (40, -22), (-40, -22), (40, 22), (-40, 22)]
    caixas, saida = [], []
    for cx, cy, t in zip(px, py, textos):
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


def sinal(v, casas=1, suf="%"):
    return "–" if pd.isna(v) else f"{'+' if v >= 0 else ''}{br(v, casas)}{suf}"


# --------------------------------------------------------------------------------------
# Cálculos de apoio
# --------------------------------------------------------------------------------------
# Composição anidro/hidratado por empresa (independe da medida escolhida)
mix_emp = cap_ref.groupby("empresa")[["anidro", "hidratado"]].sum()
v_ind["pct_anidro"] = (mix_emp["anidro"] / (mix_emp["anidro"] + mix_emp["hidratado"])).reindex(v_ind.index)

# Ponte da capacidade entre os dois meses, por planta (CNPJ)
if mes_comp is not None:
    a0 = cap_comp.set_index("cnpj")[med]
    a1 = cap_ref.set_index("cnpj")[med]
    entradas = a1[~a1.index.isin(a0.index)]
    saidas = a0[~a0.index.isin(a1.index)]
    comuns = a1[a1.index.isin(a0.index)] - a0[a0.index.isin(a1.index)].reindex(a1[a1.index.isin(a0.index)].index)
    ponte = {"Entradas de plantas": entradas.sum(), "Ampliações": comuns[comuns > 0].sum(),
             "Reduções": comuns[comuns < 0].sum(), "Saídas de plantas": -saidas.sum()}
else:
    entradas = saidas = comuns = pd.Series(dtype=float)
    ponte = {}

info_planta = pd.concat([cap_comp, cap_ref]).drop_duplicates("cnpj", keep="last").set_index("cnpj")

# --------------------------------------------------------------------------------------
# Cabeçalho
# --------------------------------------------------------------------------------------
st.title("Monitor Setorial de Bioenergia")
st.caption(
    f"Capacidade: ANP, {mes_txt(mes_ref)}" + (f" vs {mes_txt(mes_comp)}" if mes_comp is not None else "")
    + f" · Indicadores: Valor 1000 {info_valor['edicao']} (exercício {info_valor['ano_atual']}) · "
    + f"{len(pool)} empresa(s) selecionada(s)"
)

aba_setor, aba_fin, aba_pool, aba_dados = st.tabs(
    ["Capacidade do setor", "Desempenho financeiro", "Empresas selecionadas", "Dados e vínculos"])

# ======================================================================================
# 1. CAPACIDADE DO SETOR (ANP)
# ======================================================================================
with aba_setor:
    pool_ref = emp_ref[emp_ref.index.isin(pool_set)]["cap"].sum()
    pool_comp = emp_comp[emp_comp.index.isin(pool_set)]["cap"].sum()
    part_ref = pool_ref / total_ref if total_ref else np.nan
    part_comp = pool_comp / total_comp if total_comp else np.nan
    share = emp_ref["cap"] / total_ref
    cr4, cr10 = share.head(4).sum(), share.head(10).sum()
    hhi = ((share * 100) ** 2).sum()
    vs = f" vs {mes_txt(mes_comp)}" if mes_comp is not None else ""

    # Destaques (frases montadas só com os números do período)
    itens = [f"Capacidade autorizada do setor ({MEDIDAS[med][0].lower()}) de <b>{fmt(total_ref, 'm3')} m³/d</b> em "
             f"{mes_txt(mes_ref)}" + (f", <b>{fmt_var(total_ref, total_comp)}</b>{vs}." if mes_comp is not None else ".")]
    if mes_comp is not None:
        uf_d = (cap_ref.groupby("uf")[med].sum() - cap_comp.groupby("uf")[med].sum()).fillna(
            cap_ref.groupby("uf")[med].sum()).dropna().sort_values()
        if len(uf_d):
            itens.append(f"Maior aumento absoluto em <b>{uf_d.index[-1]}</b> ({sinal(uf_d.iloc[-1], 0, ' m³/d')}); "
                         f"maior redução em <b>{uf_d.index[0]}</b> ({sinal(uf_d.iloc[0], 0, ' m³/d')}).")
        itens.append(f"<b>{len(entradas)}</b> planta(s) passaram a constar no cadastro e <b>{len(saidas)}</b> deixaram "
                     f"de constar; {int((comuns > 0).sum())} tiveram ampliação e {int((comuns < 0).sum())}, redução.")
    itens.append(f"As 4 maiores empresas somam <b>{fmt(cr4, 'pct')}</b> da capacidade e as 10 maiores, "
                 f"<b>{fmt(cr10, 'pct')}</b> (HHI = {br(hhi)}).")
    if pool:
        itens.append(f"Empresas selecionadas: <b>{fmt(pool_ref, 'm3')} m³/d</b>, <b>{fmt(part_ref, 'pct')}</b> do setor"
                     + (f" ({fmt_var(part_ref, part_comp, 'pp')}{vs})." if mes_comp is not None else "."))
    destaques(itens)

    c = st.columns(5)
    c[0].metric(f"Setor (m³/d)", fmt(total_ref, "m3"),
                None if mes_comp is None else fmt_var(total_ref, total_comp) + vs, delta_color="off")
    c[1].metric("Plantas autorizadas", fmt(cap_ref["cnpj"].nunique()),
                None if mes_comp is None else f"{cap_ref['cnpj'].nunique() - cap_comp['cnpj'].nunique():+d}{vs}",
                delta_color="off")
    c[2].metric("Empresas", fmt(len(emp_ref)), help="Raízes de CNPJ, agrupadas quando há vínculo de grupo.")
    c[3].metric("Selecionadas (m³/d)", fmt(pool_ref, "m3"),
                None if mes_comp is None else fmt_var(pool_ref, pool_comp) + vs, delta_color="off")
    c[4].metric("Participação das selecionadas", fmt(part_ref, "pct"),
                None if mes_comp is None else fmt_var(part_ref, part_comp, "pp") + vs, delta_color="off")

    # --- Gráfico: capacidade por região (área empilhada) ----------------------------------
    reg = anp.groupby(["data", "regiao"])[med].sum().unstack().fillna(0)
    reg = reg[reg.iloc[-1].sort_values(ascending=False).index]
    fig = go.Figure()
    for i, r_ in enumerate(reg.columns):
        fig.add_scatter(x=reg.index, y=reg[r_], name=r_, mode="lines", stackgroup="um",
                        line=dict(width=0.6, color="white"), fillcolor=CORES_REGIAO[i % len(CORES_REGIAO)],
                        customdata=[fmt(v, "m3") for v in reg[r_]],
                        hovertemplate=f"{r_} · %{{x|%m/%Y}}: %{{customdata}} m³/d<extra></extra>")
    fig.add_vline(x=mes_ref, line=dict(color=TINTA_3, width=0.8, dash="dash"))
    tema_bw(fig, 460, num.grafico("Capacidade autorizada por região"),
            f"{ROT_MED}, mensal · tracejado: mês de referência", legenda=True, fonte=FONTE_ANP)
    fig.update_yaxes(tickformat=",.0f", rangemode="tozero")
    fig.update_xaxes(tickformat="%Y", dtick="M12")
    mostrar(fig)
    n_ini = anp[anp["data"] == MESES[0]]["cnpj"].nunique()
    st.caption(f"O primeiro mês da série ({mes_txt(MESES[0])}) tem {n_ini} plantas, contra {cap_ref['cnpj'].nunique()} em "
               f"{mes_txt(mes_ref)}; parte do crescimento inicial reflete a ampliação do cadastro da ANP.")

    c1, c2 = st.columns(2)
    # --- Gráfico: ponte da capacidade -------------------------------------------------------
    with c1:
        if ponte:
            nomes = [mes_txt(mes_comp)] + [n_.replace(" de ", "<br>de ") for n_ in ponte] + [mes_txt(mes_ref)]
            vals = [total_comp] + list(ponte.values()) + [total_ref]
            fig = go.Figure(go.Waterfall(
                x=nomes, y=vals, measure=["absolute"] + ["relative"] * len(ponte) + ["total"],
                increasing=dict(marker=dict(color=AUMENTO)), decreasing=dict(marker=dict(color=REDUCAO)),
                totals=dict(marker=dict(color=TOTAL)), connector=dict(line=dict(color="#BFBFBF", width=0.8)),
                text=[fmt(v, "m3") if i in (0, len(vals) - 1) else sinal(v, 0, "") for i, v in enumerate(vals)],
                textposition="outside", textfont=dict(size=11, color=TINTA), cliponaxis=False,
                hovertemplate="%{x}: %{text} m³/d<extra></extra>",
            ))
            acum_p = np.cumsum([total_comp] + list(ponte.values()))
            lo = min(acum_p.min(), total_ref) * 0.97
            hi = max(acum_p.max(), total_ref) * 1.03
            tema_bw(fig, 450, num.grafico("Ponte da capacidade"),
                    f"m³/d · por planta (CNPJ) · {mes_txt(mes_comp)} → {mes_txt(mes_ref)}", fonte=FONTE_ANP,
                    margem=dict(b=95))
            fig.update_yaxes(range=[lo, hi], tickformat=",.0f")
            fig.update_xaxes(showgrid=False, tickangle=0, tickfont=dict(size=11, color=TINTA))
            mostrar(fig)
        else:
            st.info("Escolha um mês de comparação para ver a ponte da capacidade.")

    # --- Gráfico: curva de concentração ---------------------------------------------------
    with c2:
        acum = share.cumsum().values
        x = np.arange(1, len(acum) + 1)
        fig = go.Figure()
        fig.add_scatter(x=x, y=acum, mode="lines", line=dict(color=TINTA, width=1.6), showlegend=False,
                        customdata=list(zip(share.index, [fmt(v, "pct") for v in acum])),
                        hovertemplate="%{x} maiores (até %{customdata[0]}): %{customdata[1]}<extra></extra>")
        for k_, v_ in ((4, cr4), (10, cr10)):
            fig.add_scatter(x=[k_], y=[v_], mode="markers+text", marker=dict(size=7, color=TINTA), showlegend=False,
                            text=[f"  {k_} maiores: {fmt(v_, 'pct')}"], textposition="middle right",
                            textfont=dict(size=11, color=TINTA_2), hoverinfo="skip")
        pos_sel = [(i + 1, e, acum[i]) for i, e in enumerate(share.index) if e in pool_set]
        if pos_sel:
            fig.add_scatter(x=[p_[0] for p_ in pos_sel], y=[p_[2] for p_ in pos_sel], mode="markers", name="Selecionadas",
                            marker=dict(size=9, color=POOL, line=dict(color="white", width=1)),
                            customdata=[[p_[1], p_[0]] for p_ in pos_sel],
                            hovertemplate="%{customdata[0]}: %{customdata[1]}ª maior<extra></extra>")
        tema_bw(fig, 430, num.grafico("Concentração da capacidade"),
                "Participação acumulada, da maior para a menor empresa",
                legenda=bool(pos_sel), fonte=FONTE_ANP)
        fig.update_xaxes(title_text="Número de empresas (ordenadas por capacidade)", type="log",
                         tickvals=[1, 2, 5, 10, 20, 50, 100, 200], ticktext=["1", "2", "5", "10", "20", "50", "100", "200"])
        fig.update_yaxes(tickformat=".0%", range=[0, 1.02])
        mostrar(fig)

    c1, c2 = st.columns(2)
    # --- Gráfico: capacidade por estado -----------------------------------------------------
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
        tema_bw(fig, 140 + 25 * len(uf), num.grafico("Capacidade por estado"),
                f"m³/d · {mes_txt(mes_ref)} · % = participação do estado no setor", legenda=True, fonte=FONTE_ANP,
                margem=dict(r=60, l=130))
        fig.update_xaxes(tickformat=",.0f", range=[0, uf.max() * 1.15])
        mostrar(fig)

    # --- Gráfico: composição anidro × hidratado por região ----------------------------------
    with c2:
        mx = cap_ref.groupby("regiao")[["anidro", "hidratado"]].sum()
        mx.loc["Brasil"] = mx.sum()
        if pool:
            mx.loc["Selecionadas"] = cap_ref[cap_ref["empresa"].isin(pool_set)][["anidro", "hidratado"]].sum()
        mx["tot"] = mx["anidro"] + mx["hidratado"]
        mx = mx[mx["tot"] > 0]
        ordem_m = [r_ for r_ in mx.drop(index=[i for i in ("Brasil", "Selecionadas") if i in mx.index])
                   .sort_values("tot").index] + [i for i in ("Selecionadas", "Brasil") if i in mx.index]
        mx = mx.loc[ordem_m]
        pa = mx["anidro"] / mx["tot"]
        fig = go.Figure()
        fig.add_bar(y=mx.index, x=pa, orientation="h", name="Anidro", marker_color=POOL,
                    text=[fmt(v, "pct") for v in pa], textposition="inside", insidetextanchor="middle",
                    textfont=dict(color="white", size=11), hovertemplate="%{y} · anidro: %{text}<extra></extra>")
        fig.add_bar(y=mx.index, x=1 - pa, orientation="h", name="Hidratado", marker_color="#C9D4DF",
                    text=[fmt(v, "pct") for v in 1 - pa], textposition="inside", insidetextanchor="middle",
                    textfont=dict(color=TINTA, size=11), hovertemplate="%{y} · hidratado: %{text}<extra></extra>")
        fig.update_traces(marker_line_color="white", marker_line_width=1.5)
        fig.update_layout(barmode="stack", legend_traceorder="normal", bargap=0.35)
        tema_bw(fig, 140 + 40 * len(mx), num.grafico("Composição da capacidade autorizada"),
                f"% da soma anidro + hidratado · {mes_txt(mes_ref)}", legenda=True, fonte=FONTE_ANP,
                margem=dict(l=110))
        fig.update_xaxes(tickformat=".0%", range=[0, 1])
        fig.update_yaxes(ticktext=[f"<b>{i}</b>" if i in ("Brasil", "Selecionadas") else i for i in mx.index],
                         tickvals=list(mx.index))
        mostrar(fig)

    # --- Gráfico: porte das plantas ---------------------------------------------------------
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
    tema_bw(fig, 400, num.grafico("Porte das plantas"),
            f"{ROT_MED} por planta · {mes_txt(mes_ref)} · {r['n']} plantas · Q1 {fmt(r['q1'], 'm3')} · "
            f"Q3 {fmt(r['q3'], 'm3')}", legenda=True, fonte=FONTE_ANP)
    fig.update_xaxes(title_text="m³/d por planta", tickformat=",.0f")
    fig.update_yaxes(title_text="Número de plantas", rangemode="tozero")
    fig.update_layout(bargap=0.05)
    mostrar(fig)

    # --- Tabela: maiores empresas ------------------------------------------------------------
    titulo_tabela("Maiores empresas por capacidade autorizada", f"{mes_txt(mes_ref)} · m³/d · em negrito: selecionadas")
    top = emp_ref.head(15)
    mix_top = mix_emp.reindex(top.index)
    t = pd.DataFrame({
        "Pos.": range(1, len(top) + 1),
        "Empresa": top.index,
        "Capacidade (m³/d)": [fmt(v, "m3") for v in top["cap"]],
        "Part. setor": [fmt(v / total_ref, "pct") for v in top["cap"]],
        "Part. acumulada": [fmt(v, "pct") for v in (top["cap"] / total_ref).cumsum()],
        f"Var.{vs}": [fmt_var(v, emp_comp["cap"].get(e, np.nan)) for e, v in top["cap"].items()],
        "% anidro": [fmt(a / (a + h), "pct") if (a + h) else "–" for a, h in zip(mix_top["anidro"], mix_top["hidratado"])],
        "Plantas": top["plantas"].values,
        "UFs": top["ufs"].values,
    })
    sty = t.style.apply(lambda row: ["font-weight: bold" if row["Empresa"] in pool_set else "" for _ in row], axis=1)
    st.dataframe(sty, hide_index=True, width="stretch")
    fonte_tabela(FONTE_ANP)

    # --- Tabela: movimentos do período --------------------------------------------------------
    if mes_comp is not None:
        titulo_tabela("Principais movimentos de capacidade no período",
                      f"{mes_txt(mes_comp)} → {mes_txt(mes_ref)} · plantas que entraram ou saíram do cadastro e maiores "
                      "variações entre plantas presentes nos dois meses")
        mov = pd.concat([
            pd.DataFrame({"cnpj": entradas.index, "Movimento": "Entrada", "Variação (m³/d)": entradas.values}),
            pd.DataFrame({"cnpj": saidas.index, "Movimento": "Saída", "Variação (m³/d)": -saidas.values}),
            pd.DataFrame({"cnpj": comuns.index, "Movimento": np.where(comuns > 0, "Ampliação", "Redução"),
                          "Variação (m³/d)": comuns.values}),
        ])
        mov = mov[mov["Variação (m³/d)"] != 0]
        mov["abs"] = mov["Variação (m³/d)"].abs()
        mov = mov.sort_values("abs", ascending=False).head(15)
        if mov.empty:
            st.caption("Sem movimentos no período.")
        else:
            ip = info_planta.reindex(mov["cnpj"])
            t = pd.DataFrame({
                "Movimento": mov["Movimento"].values, "Empresa": ip["empresa"].values,
                "Município": ip["municipio"].str.title().values, "UF": ip["uf"].values,
                "Variação (m³/d)": [sinal(v, 0, "") for v in mov["Variação (m³/d)"]],
                f"Capacidade em {mes_txt(mes_ref)}": [fmt(cap_ref.set_index("cnpj")[med].get(c_, 0), "m3")
                                                       for c_ in mov["cnpj"]],
            })
            st.dataframe(t, hide_index=True, width="stretch")
            fonte_tabela(FONTE_ANP)
            st.caption("Entrada e saída são contadas por CNPJ da planta: uma troca de CNPJ ou de razão social na mesma "
                       "unidade aparece como uma saída e uma entrada.")

# ======================================================================================
# 2. DESEMPENHO FINANCEIRO (VALOR 1000)
# ======================================================================================
with aba_fin:
    rv = resumo(valor_s["receita"])
    n_prej = int((valor_s["lucro"] < 0).sum())
    rec_tot = valor_s["receita"].sum()
    rec_pool = valor_s[valor_s["empresa"].isin(pool_set)]["receita"].sum()
    sel_v = v_ind[v_ind.index.isin(pool_set)]
    itens = [
        f"<b>{len(valor_s)}</b> empresas de {', '.join(setor_sel)} no Valor 1000 {info_valor['edicao']}, com receita somada "
        f"de <b>R$ {fmt(rec_tot / 1000, 'dec')} bilhões</b> no exercício {info_valor['ano_atual']}.",
        f"Receita mediana de <b>R$ {fmt(rv['med'], 'mm')} milhões</b> e variação mediana da receita de "
        f"<b>{fmt(valor_s['var_receita'].median(), 'pct_raw')}</b>; "
        f"{int((valor_s['var_receita'] > 0).sum())} empresas aumentaram a receita e {int((valor_s['var_receita'] < 0).sum())} reduziram.",
        f"Margem líquida mediana de <b>{fmt(valor_s['margem'].median(), 'pct')}</b>; <b>{n_prej}</b> empresas tiveram prejuízo.",
    ]
    if len(sel_v):
        itens.append(f"Selecionadas: <b>{fmt(rec_pool / rec_tot, 'pct')}</b> da receita do grupo; "
                     f"{int((sel_v['margem'] > valor_s['margem'].median()).sum())} de {len(sel_v)} com margem acima da "
                     f"mediana e {int((sel_v['lucro'] < 0).sum())} com prejuízo.")
    destaques(itens)

    # --- Gráfico: distribuição dos indicadores -------------------------------------------------
    inds = ["receita", "var_receita", "margem", "var_lucro"]
    altura = 560
    fig = make_subplots(rows=2, cols=2, horizontal_spacing=0.06, vertical_spacing=0.24)
    for i, k in enumerate(inds):
        rr, cc = i // 2 + 1, i % 2 + 1
        lab, tp, _, log = INDICADORES[k]
        s = v_ind[k].dropna()
        if log:
            s = s[s > 0]
        r = resumo(s)
        lo, hi = faixa_exibicao(s, log)
        fig.add_vrect(x0=r["q1"], x1=r["q3"], fillcolor=IQR, line_width=0, layer="below", row=rr, col=cc)
        fig.add_vline(x=r["med"], line=dict(color=TINTA_2, width=1, dash="dash"), layer="below", row=rr, col=cc)
        xs = s.clip(lo, hi) if not log else s
        simb = np.array(["triangle-right" if v > hi else "triangle-left" if v < lo else "circle" for v in s])
        em_pool = np.array([e in pool_set for e in s.index])
        rng = np.random.default_rng(7)
        jit = np.where(em_pool, 0.42 + rng.uniform(-0.08, 0.08, len(s)), rng.uniform(-0.6, 0.05, len(s)))
        for grupo_, cor_, tam_, nome_ in ((~em_pool, SETOR, 7, "Setor"), (em_pool, POOL, 10, "Selecionadas")):
            if not grupo_.any():
                continue
            fig.add_scatter(
                x=xs.values[grupo_], y=jit[grupo_], mode="markers", row=rr, col=cc, name=nome_, showlegend=(i == 0),
                marker=dict(size=tam_, color=cor_, symbol=list(simb[grupo_]), line=dict(color="white", width=0.8)),
                customdata=[[e, fmt(v, tp), quartil(v, s)] for e, v in s[grupo_].items()],
                hovertemplate="<b>%{customdata[0]}</b><br>%{customdata[1]}<br>%{customdata[2]}<extra></extra>",
            )
        eixo = ticks_log(lo, hi) if log else (
            dict(tickformat=".0%") if tp == "pct" else dict(ticksuffix="%", tickformat=",.0f"))
        fig.update_xaxes(range=[np.log10(lo), np.log10(hi)] if log else [lo, hi], row=rr, col=cc, **eixo)
        fig.update_yaxes(range=[-0.8, 0.7], showticklabels=False, ticks="", showgrid=False, row=rr, col=cc)
    tema_bw(fig, altura, num.grafico("Distribuição das empresas por indicador"),
            "Linha de baixo: setor · linha de cima: selecionadas · faixa: 1º a 3º quartil · tracejado: mediana · "
            "▸◂ valor além da escala", fonte=FONTE_VALOR, legenda=True, margem=dict(t=115))
    faixas_faceta(fig, [INDICADORES[k][0] + (" · escala log" if INDICADORES[k][3] else "") for k in inds], altura)
    mostrar(fig)

    c1, c2 = st.columns(2)
    # --- Gráfico: receita × capacidade (posicionamento, sem ajuste) ------------------------------
    with c1:
        d = v_ind[["receita", "cap"]].dropna()
        d = d[(d["receita"] > 0) & (d["cap"] > 0)]
        if len(d) >= 2:
            fig = go.Figure()
            fig.add_vline(x=d["cap"].median(), line=dict(color=TINTA_3, width=0.8, dash="dash"))
            fig.add_hline(y=d["receita"].median(), line=dict(color=TINTA_3, width=0.8, dash="dash"))
            for grupo_, cor_, tam_, nome_ in ((~d.index.isin(pool_set), SETOR, 8, "Setor"),
                                             (d.index.isin(pool_set), POOL, 11, "Selecionadas")):
                sub = d[grupo_]
                if sub.empty:
                    continue
                fig.add_scatter(x=sub["cap"], y=sub["receita"], mode="markers", name=nome_,
                                marker=dict(size=tam_, color=cor_, line=dict(color="white", width=1)),
                                customdata=[[e, fmt(r_["cap"], "m3"), fmt(r_["receita"], "mm")] for e, r_ in sub.iterrows()],
                                hovertemplate="<b>%{customdata[0]}</b><br>Capacidade: %{customdata[1]} m³/d"
                                              "<br>Receita: R$ %{customdata[2]} MM<extra></extra>")
            lx, hx = d["cap"].min() / 1.5, d["cap"].max() * 1.5
            ly, hy = d["receita"].min() / 1.5, d["receita"].max() * 1.5
            sel_d = d[d.index.isin(pool_set)]
            W, H = 620, 330
            pxs = [(np.log10(v) - np.log10(lx)) / (np.log10(hx) - np.log10(lx)) * W for v in d["cap"]]
            pys = [H - (np.log10(v) - np.log10(ly)) / (np.log10(hy) - np.log10(ly)) * H for v in d["receita"]]
            idx_sel = [i for i, e in enumerate(d.index) if e in pool_set]
            offs = rotulos_sem_sobreposicao([pxs[i] for i in idx_sel] + [pxs[i] for i in range(len(d)) if i not in idx_sel],
                                            [pys[i] for i in idx_sel] + [pys[i] for i in range(len(d)) if i not in idx_sel],
                                            list(sel_d.index) + [""] * (len(d) - len(idx_sel)), W, H)[:len(idx_sel)]
            for (e, r_), (ox, oy) in zip(sel_d.iterrows(), offs):
                fig.add_annotation(x=np.log10(r_["cap"]), y=np.log10(r_["receita"]), text=e, ax=ox, ay=oy,
                                   showarrow=True, arrowhead=0, arrowwidth=0.6, standoff=6,
                                   arrowcolor="#9A9A9A" if (abs(ox) > 25 or abs(oy) > 20) else "rgba(0,0,0,0)",
                                   font=dict(size=10.5, color=POOL))
            tema_bw(fig, 480, num.grafico("Receita × capacidade autorizada"),
                    f"Escalas log · tracejado: medianas · {len(d)} empresas", legenda=True,
                    fonte=f"{FONTE_VALOR}; {FONTE_ANP}")
            fig.update_xaxes(title_text="Capacidade (m³/d)", range=[np.log10(lx), np.log10(hx)], **ticks_log(lx, hx))
            fig.update_yaxes(title_text="Receita líquida (R$ MM)", range=[np.log10(ly), np.log10(hy)], **ticks_log(ly, hy))
            mostrar(fig)

    # --- Gráfico: posição no ranking (slope chart) -----------------------------------------------
    with c2:
        d = sel_v[["class_ant", "class_atual"]].dropna()
        if d.empty:
            st.info("Sem ranking comparável para as empresas selecionadas.")
        else:
            fig = go.Figure()
            a0n, a1n = str(info_valor["ano_ant"]), str(info_valor["ano_atual"])
            for e, r_ in d.iterrows():
                dif = r_["class_ant"] - r_["class_atual"]
                cor_ = AUMENTO if dif > 0 else REDUCAO if dif < 0 else TOTAL
                fig.add_scatter(x=[a0n, a1n], y=[r_["class_ant"], r_["class_atual"]], mode="lines+markers",
                                line=dict(color=cor_, width=1.8), marker=dict(size=8, color=cor_), showlegend=False,
                                cliponaxis=False, hovertemplate=f"{e}: %{{y}}º em %{{x}}<extra></extra>")

            def espalhar(vals, gap):
                """Afasta verticalmente rótulos muito próximos, mantendo a ordem."""
                ordem_ = np.argsort(vals)
                pos = np.array(vals, dtype=float)
                for j in range(1, len(ordem_)):
                    a_, b_ = ordem_[j - 1], ordem_[j]
                    if pos[b_] - pos[a_] < gap:
                        pos[b_] = pos[a_] + gap
                return pos

            faixa_y = max(d.max().max() - d.min().min(), 1)
            gap = faixa_y * 0.06
            for col_, xi, anc, fn in (("class_atual", 1, "left", lambda e, r_: f"{fmt(r_['class_atual'])}º {e} "
                                       f"({sinal(r_['class_ant'] - r_['class_atual'], 0, '')})"),
                                      ("class_ant", 0, "right", lambda e, r_: f"{fmt(r_['class_ant'])}º")):
                ys = espalhar(d[col_].values, gap)
                for (e, r_), yv in zip(d.iterrows(), ys):
                    fig.add_annotation(x=xi, y=yv, text=fn(e, r_), showarrow=False, xanchor=anc,
                                       xshift=10 if anc == "left" else -10, font=dict(size=10.5, color=TINTA))
            tema_bw(fig, 480, num.grafico("Posição no ranking Valor 1000"),
                    f"Selecionadas · azul: subiu · vermelho: caiu", fonte=FONTE_VALOR, margem=dict(r=210, l=70))
            fig.update_yaxes(autorange="reversed", title_text="Posição (1 = maior receita)", tickformat=",.0f")
            fig.update_xaxes(type="category", showgrid=False, range=[-0.35, 1.05])
            mostrar(fig)

    # --- Tabela: estatísticas do setor -----------------------------------------------------------
    titulo_tabela("Estatísticas descritivas do setor", f"{', '.join(setor_sel)} · Valor 1000 {info_valor['edicao']}")
    tab = []
    for k in ["receita", "var_receita", "lucro", "var_lucro", "margem", "rec_cap"]:
        lab, tp, _, _ = INDICADORES[k]
        base_s = serie_setor(k)
        rs, rp = resumo(base_s), resumo(v_ind.loc[v_ind.index.isin(pool_set), k])
        tab.append({"Indicador": lab, "n": rs["n"], "Mín": fmt(rs["mn"], tp), "1º quartil": fmt(rs["q1"], tp),
                    "Mediana": fmt(rs["med"], tp), "3º quartil": fmt(rs["q3"], tp), "Máx": fmt(rs["mx"], tp),
                    "Mediana selecionadas": fmt(rp["med"], tp),
                    "Selecionadas acima da mediana": f"{int((v_ind.loc[v_ind.index.isin(pool_set), k] > rs['med']).sum())} de {rp['n']}"})
    st.dataframe(pd.DataFrame(tab), hide_index=True, width="stretch")
    fonte_tabela(FONTE_VALOR)

    # --- Tabela: ranking completo ------------------------------------------------------------------
    titulo_tabela("Empresas do setor no Valor 1000", "Ordenadas pela receita · em negrito: selecionadas")
    vt = v_ind.sort_values("receita", ascending=False)
    t = pd.DataFrame({
        f"Rank {info_valor['ano_atual']}": [fmt(v) for v in vt["class_atual"]],
        f"Rank {info_valor['ano_ant']}": [fmt(v) for v in vt["class_ant"]],
        "Empresa": vt.index, "Sede": vt["sede"].values,
        "Receita (R$ MM)": [fmt(v, "mm") for v in vt["receita"]],
        "Var. receita": [fmt(v, "pct_raw") for v in vt["var_receita"]],
        "Lucro (R$ MM)": [fmt(v, "mm") for v in vt["lucro"]],
        "Margem": [fmt(v, "pct") for v in vt["margem"]],
        "Capacidade (m³/d)": [fmt(v, "m3") for v in vt["cap"]],
    })
    sty = t.style.apply(lambda row: ["font-weight: bold; background-color: #EEF2F6" if row["Empresa"] in pool_set
                                     else "" for _ in row], axis=1)
    st.dataframe(sty, hide_index=True, width="stretch", height=420)
    fonte_tabela(f"{FONTE_VALOR}; capacidade: {FONTE_ANP}, {mes_txt(mes_ref)}")

# ======================================================================================
# 3. EMPRESAS SELECIONADAS
# ======================================================================================
with aba_pool:
    if not pool:
        st.info("Escolha as empresas na barra lateral.")
    else:
        p = v_ind.loc[[e for e in pool if e in v_ind.index]]

        # --- Tabela comparativa entre pares (formato de relatório de crédito) --------------------
        titulo_tabela("Comparação entre pares",
                      f"Exercício {info_valor['ano_atual']} (Valor 1000) e capacidade em {mes_txt(mes_ref)} (ANP) · "
                      "última coluna: mediana da referência do setor")
        linhas = [
            ("Escala", "Receita líquida (R$ MM)", "receita", "mm"),
            ("Escala", f"Capacidade (m³/d)", "cap", "m3"),
            ("Escala", "Participação na capacidade do setor", "part", "pct"),
            ("Escala", "Plantas", "plantas", "num"),
            ("Resultado", "Lucro líquido (R$ MM)", "lucro", "mm"),
            ("Resultado", "Margem líquida", "margem", "pct"),
            ("Crescimento", "Variação da receita", "var_receita", "pct_raw"),
            ("Crescimento", "Variação do lucro", "var_lucro", "pct_raw"),
            ("Crescimento", f"Variação da capacidade{vs if mes_comp is not None else ''}", "var_cap", "pct_raw"),
            ("Ranking", f"Posição {info_valor['ano_atual']}", "class_atual", "num"),
            ("Ranking", f"Posição {info_valor['ano_ant']}", "class_ant", "num"),
            ("Perfil", "% anidro na capacidade", "pct_anidro", "pct"),
            ("Perfil", "Receita por capacidade (R$ mil por m³/d)", "rec_cap", "dec"),
        ]
        ref_med = {"receita": v_ind["receita"], "cap": emp_ref["cap"], "part": emp_ref["cap"] / total_ref,
                   "plantas": emp_ref["plantas"], "lucro": v_ind["lucro"], "margem": v_ind["margem"],
                   "var_receita": v_ind["var_receita"], "var_lucro": v_ind["var_lucro"], "var_cap": serie_setor("var_cap"),
                   "class_atual": None, "class_ant": None, "pct_anidro": v_ind["pct_anidro"], "rec_cap": v_ind["rec_cap"]}
        tab = []
        for grupo_, lab, k, tp in linhas:
            linha = {"Bloco": grupo_, "Indicador": lab}
            for e in p.index:
                linha[e] = fmt(p.at[e, k], tp)
            linha["Mediana do setor"] = fmt(pd.Series(ref_med[k]).median(), tp) if ref_med[k] is not None else "–"
            tab.append(linha)
        tab = pd.DataFrame(tab)
        sty = tab.style.set_properties(subset=["Mediana do setor"], **{"background-color": "#F2F2F2", "font-style": "italic"})
        st.dataframe(sty, hide_index=True, width="stretch", height=38 + 35 * len(tab))
        fonte_tabela(f"{FONTE_VALOR}; {FONTE_ANP}")
        st.caption("Mediana do setor: capacidade, participação, plantas e variação da capacidade usam todas as empresas "
                   "da ANP; os demais indicadores usam as empresas do Valor 1000 do setor escolhido.")

        # --- Gráfico: um indicador × setor --------------------------------------------------------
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
            tema_bw(fig, 160 + 42 * len(d), num.grafico(lab),
                    f"Faixa cinza: 1º a 3º quartil do setor · tracejado: mediana ({fmt(r['med'], tp)}) · n setor = {r['n']}",
                    fonte=FONTE_VALOR if INDICADORES[k][2] != "anp" else FONTE_ANP, margem=dict(r=190, l=200))
            eixo = ticks_log(lo, hi) if log else (
                dict(tickformat=".0%") if tp == "pct" else dict(ticksuffix="%") if tp == "pct_raw" else dict(tickformat=",.0f"))
            fig.update_xaxes(range=[np.log10(lo), np.log10(hi)] if log else [lo, hi], **eixo)
            fig.update_yaxes(tickfont=dict(size=12, color=TINTA))
            mostrar(fig)
            st.caption(f"Referência do setor: {base_txt(k)}. Posição: ordem do maior para o menor. ▸◂ = além da escala.")

        # --- Gráfico: evolução da capacidade (facetas) ------------------------------------------------
        st.divider()
        com_cap = [e for e in p.index if (anp["empresa"] == e).any()]
        if com_cap:
            ncol = 3
            nrow = int(np.ceil(len(com_cap) / ncol))
            altura = 210 * nrow + 150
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
            tema_bw(fig, altura, num.grafico("Evolução da capacidade autorizada por empresa"),
                    f"{ROT_MED} · escala própria em cada painel", fonte=FONTE_ANP, margem=dict(t=115))
            faixas_faceta(fig, com_cap, altura)
            mostrar(fig)

        # --- Tabela: plantas ---------------------------------------------------------------------------
        pl = cap_ref[cap_ref["empresa"].isin(pool_set)].sort_values(["empresa", "uf", "municipio"])
        titulo_tabela("Plantas das empresas selecionadas", f"Cadastro da ANP em {mes_txt(mes_ref)}")
        if pl.empty:
            st.info("Nenhuma planta das empresas selecionadas no mês de referência.")
        else:
            st.dataframe(pd.DataFrame({
                "Empresa": pl["empresa"], "Razão social (ANP)": pl["razao"], "CNPJ": pl["cnpj"],
                "Município": pl["municipio"].str.title(), "UF": pl["uf"],
                "Anidro (m³/d)": [fmt(v, "m3") for v in pl["anidro"]],
                "Hidratado (m³/d)": [fmt(v, "m3") for v in pl["hidratado"]],
            }), hide_index=True, width="stretch")
            fonte_tabela(FONTE_ANP)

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
