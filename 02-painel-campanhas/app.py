"""
Painel de acompanhamento de campanhas de incentivo (Streamlit).

Rodar:  streamlit run app.py
"""
import io
import json
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st

import metricas as m

PASTA_DADOS = Path(__file__).parent / "dados_exemplo"

st.set_page_config(page_title="Painel de Campanhas", page_icon="📊", layout="wide")


# ---------------------------------------------------------------------------
# Dados
# ---------------------------------------------------------------------------
@st.cache_data
def carregar_campanhas(pasta: str) -> dict:
    campanhas = {}
    for csv in sorted(Path(pasta).glob("*.csv")):
        mec = json.loads(csv.with_suffix(".json").read_text(encoding="utf-8"))
        df = pd.read_csv(csv, sep=";", dtype={"cod_vendedor": str})
        campanhas[mec["campanha"]] = {"df": df, "mecanica": mec}
    return campanhas


def fmt_num(v, casas=0):
    if v is None or pd.isna(v):
        return "-"
    return f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_moeda(v):
    return "R$ " + fmt_num(v, 2)


campanhas = carregar_campanhas(str(PASTA_DADOS))
if not campanhas:
    st.error("Nenhuma campanha encontrada. Rode antes: python gerar_dados_exemplo.py")
    st.stop()

# ---------------------------------------------------------------------------
# Barra lateral: campanha e visão
# ---------------------------------------------------------------------------
st.sidebar.title("📊 Campanhas")
nome_campanha = st.sidebar.selectbox("Campanha", list(campanhas))
camp = campanhas[nome_campanha]
mec = camp["mecanica"]
faixas = [m.Faixa(**f) for f in mec["faixas"]]
unidade = mec.get("unidade", "")

referencia = st.sidebar.date_input("Data de referência", value=date.today(), format="DD/MM/YYYY")
inicio, fim = date.fromisoformat(mec["inicio"]), date.fromisoformat(mec["fim"])
du_total, du_dec = m.ritmo(inicio, fim, referencia)

base = m.preparar(camp["df"], faixas)

visao = st.sidebar.radio("Visão", ["Trade (todas)", "Gerente", "Supervisor", "Vendedor"])
filtro = base
if visao == "Gerente":
    g = st.sidebar.selectbox("Gerência", sorted(base["gerencia"].unique()))
    filtro = base[base["gerencia"] == g]
elif visao == "Supervisor":
    e = st.sidebar.selectbox("Equipe", sorted(base["equipe"].unique()))
    filtro = base[base["equipe"] == e]
elif visao == "Vendedor":
    v = st.sidebar.selectbox("Vendedor", sorted(base.loc[~base["vago"], "vendedor"].unique()))
    filtro = base[base["vendedor"] == v]

st.sidebar.markdown("**Faixas de premiação**")
for f in sorted(faixas, key=lambda x: x.minimo_pct):
    st.sidebar.markdown(f"- A partir de {f.minimo_pct:.0f}% da meta: {fmt_moeda(f.premio)}")

# ---------------------------------------------------------------------------
# Cabeçalho e indicadores
# ---------------------------------------------------------------------------
st.title(nome_campanha)
st.caption(f"Período: {inicio:%d/%m/%Y} a {fim:%d/%m/%Y} · {du_dec} de {du_total} dias úteis decorridos "
           f"(vendas até o dia anterior) · Dados fictícios")

r = m.resumo(filtro, du_total, du_dec)
c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Meta", f"{fmt_num(r['meta'])} {unidade}")
c2.metric("Realizado", f"{fmt_num(r['realizado'])} {unidade}")
c3.metric("Atingimento", f"{fmt_num(r['atingimento_pct'], 1)}%")
c4.metric("Projeção no ritmo atual",
          f"{fmt_num(r['projecao_pct'], 1)}%" if r["projecao_pct"] is not None else "-",
          delta=(f"{fmt_num(r['projecao_pct'] - 100, 1)} p.p. vs meta" if r["projecao_pct"] is not None else None))
c5.metric("Prêmio acumulado", fmt_moeda(r["premio_total"]))

# ---------------------------------------------------------------------------
# Insights e alertas
# ---------------------------------------------------------------------------
col_ins, col_al = st.columns([3, 2])
with col_ins:
    st.subheader("Insights")
    for linha in m.insights(filtro, r, faixas, du_total, du_dec, unidade):
        st.markdown(f"- {linha}")
with col_al:
    st.subheader("Alertas de conferência")
    lista = m.alertas(filtro)
    if lista:
        for a in lista:
            st.warning(a)
    else:
        st.success("Nenhuma inconsistência encontrada na base.")

# ---------------------------------------------------------------------------
# Gráfico e tabelas
# ---------------------------------------------------------------------------
if visao in ("Trade (todas)", "Gerente"):
    nivel = "gerencia" if visao == "Trade (todas)" else "equipe"
    st.subheader("Atingimento por " + ("gerência" if nivel == "gerencia" else "equipe"))
    grupos = m.por_grupo(filtro, nivel)
    st.bar_chart(grupos.set_index(nivel)["atingimento_pct"], horizontal=True, y_label="% da meta")

st.subheader("Vendedores")
tabela = filtro[["gerencia", "equipe", "cod_vendedor", "vendedor", "meta", "realizado", "atingimento_pct",
                 "falta_proxima_faixa", "premio"]].sort_values("atingimento_pct", ascending=False)
st.dataframe(
    tabela,
    hide_index=True,
    use_container_width=True,
    column_config={
        "gerencia": "Gerência", "equipe": "Equipe", "cod_vendedor": "Código", "vendedor": "Vendedor",
        "meta": st.column_config.NumberColumn("Meta", format="%d"),
        "realizado": st.column_config.NumberColumn("Realizado", format="%d"),
        "atingimento_pct": st.column_config.ProgressColumn("Atingimento", format="%.1f%%", min_value=0,
                                                           max_value=150),
        "falta_proxima_faixa": st.column_config.NumberColumn("Falta p/ próxima faixa", format="%.0f"),
        "premio": st.column_config.NumberColumn("Prêmio (R$)", format="%.2f"),
    },
)

# ---------------------------------------------------------------------------
# Fechamento para o financeiro
# ---------------------------------------------------------------------------
st.subheader("Fechamento para o financeiro")
fech = m.fechamento(base, nome_campanha)
st.write(f"{len(fech)} vendedores com prêmio, total de {fmt_moeda(fech['premio'].sum())}.")
buffer = io.BytesIO()
with pd.ExcelWriter(buffer, engine="openpyxl") as w:
    fech.to_excel(w, sheet_name="Fechamento", index=False)
    m.por_grupo(base, "gerencia").to_excel(w, sheet_name="Resumo por gerência", index=False)
st.download_button("Baixar fechamento (.xlsx)", buffer.getvalue(),
                   file_name=f"fechamento_{nome_campanha.replace(' ', '_')}.xlsx",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
