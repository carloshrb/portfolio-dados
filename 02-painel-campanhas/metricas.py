"""
Regras de cálculo do painel de campanhas, separadas da interface para poderem ser testadas.

Tudo aqui é função pura: recebe DataFrames ou datas e devolve números, tabelas ou textos.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date, timedelta

import pandas as pd


# ---------------------------------------------------------------------------
# Calendário: dias úteis com feriados nacionais
# ---------------------------------------------------------------------------
def pascoa(ano: int) -> date:
    """Domingo de Páscoa (algoritmo de Meeus/Jones/Butcher)."""
    a, b, c = ano % 19, ano // 100, ano % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    mes = (h + l - 7 * m + 114) // 31
    dia = ((h + l - 7 * m + 114) % 31) + 1
    return date(ano, mes, dia)


def feriados_nacionais(ano: int) -> set[date]:
    fixos = [(1, 1), (4, 21), (5, 1), (9, 7), (10, 12), (11, 2), (11, 15), (11, 20), (12, 25)]
    p = pascoa(ano)
    moveis = [p - timedelta(days=48), p - timedelta(days=47),  # Carnaval (segunda e terça)
              p - timedelta(days=2),                           # Sexta-feira Santa
              p + timedelta(days=60)]                          # Corpus Christi
    return {date(ano, m, d) for m, d in fixos} | set(moveis)


def dias_uteis(inicio: date, fim: date, extras: set[date] | None = None) -> list[date]:
    """Dias de semana que não são feriado nacional nem um dia sem expediente cadastrado (extras)."""
    feriados = set(extras or ())
    for ano in range(inicio.year, fim.year + 1):
        feriados |= feriados_nacionais(ano)
    dias, d = [], inicio
    while d <= fim:
        if d.weekday() < 5 and d not in feriados:
            dias.append(d)
        d += timedelta(days=1)
    return dias


def ritmo(inicio: date, fim: date, referencia: date, ate_ontem: bool = True,
          extras: set[date] | None = None) -> tuple[int, int]:
    """(dias úteis da campanha, dias úteis decorridos). As vendas costumam fechar até ontem."""
    uteis = dias_uteis(inicio, fim, extras)
    limite = referencia - timedelta(days=1) if ate_ontem else referencia
    return len(uteis), sum(1 for d in uteis if d <= limite)


# ---------------------------------------------------------------------------
# Mecânica de premiação
# ---------------------------------------------------------------------------
@dataclass
class Faixa:
    minimo_pct: float   # % da meta a partir do qual a faixa vale
    premio: float       # valor em R$


def premio_por_atingimento(pct: float, faixas: list[Faixa]) -> float:
    """Maior faixa alcançada. Abaixo da primeira faixa, não há prêmio."""
    valor = 0.0
    for f in sorted(faixas, key=lambda x: x.minimo_pct):
        if pct >= f.minimo_pct:
            valor = f.premio
    return valor


def proxima_faixa(pct: float, faixas: list[Faixa]) -> Faixa | None:
    for f in sorted(faixas, key=lambda x: x.minimo_pct):
        if pct < f.minimo_pct:
            return f
    return None


# ---------------------------------------------------------------------------
# Cálculos da campanha
# ---------------------------------------------------------------------------
def preparar(df: pd.DataFrame, faixas: list[Faixa]) -> pd.DataFrame:
    """Adiciona atingimento, gap, prêmio atual e quanto falta para a próxima faixa."""
    out = df.copy()
    out["meta"] = pd.to_numeric(out["meta"], errors="coerce").fillna(0)
    out["realizado"] = pd.to_numeric(out["realizado"], errors="coerce").fillna(0)
    out["vago"] = out["vendedor"].str.upper().str.contains("VAGO", na=False)
    out["atingimento_pct"] = (out["realizado"] / out["meta"].where(out["meta"] > 0) * 100).round(1)
    out["gap"] = (out["meta"] - out["realizado"]).clip(lower=0)
    out["premio"] = [premio_por_atingimento(p, faixas) if pd.notna(p) else 0.0 for p in out["atingimento_pct"]]

    def falta_proxima(row):
        if pd.isna(row["atingimento_pct"]):
            return None
        f = proxima_faixa(row["atingimento_pct"], faixas)
        return None if f is None else max(row["meta"] * f.minimo_pct / 100 - row["realizado"], 0)

    out["falta_proxima_faixa"] = out.apply(falta_proxima, axis=1)
    return out


def resumo(df: pd.DataFrame, du_total: int, du_dec: int) -> dict:
    meta, real = float(df["meta"].sum()), float(df["realizado"].sum())
    pct = real / meta * 100 if meta else 0.0
    projecao = real / du_dec * du_total if du_dec else None
    return {
        "meta": meta,
        "realizado": real,
        "atingimento_pct": pct,
        "gap": max(meta - real, 0.0),
        "projecao": projecao,
        "projecao_pct": (projecao / meta * 100) if (projecao is not None and meta) else None,
        "necessario_por_dia": (max(meta - real, 0) / (du_total - du_dec)) if du_total > du_dec else None,
        "premio_total": float(df["premio"].sum()),
        "vendedores": int((~df["vago"]).sum()),
    }


def por_grupo(df: pd.DataFrame, coluna: str) -> pd.DataFrame:
    g = df.groupby(coluna, as_index=False).agg(meta=("meta", "sum"), realizado=("realizado", "sum"),
                                               premio=("premio", "sum"), vendedores=("vendedor", "count"))
    g["atingimento_pct"] = (g["realizado"] / g["meta"] * 100).round(1)
    return g.sort_values("atingimento_pct", ascending=False)


# ---------------------------------------------------------------------------
# Alertas de conferência e insights (texto calculado, sem IA)
# ---------------------------------------------------------------------------
def alertas(df: pd.DataFrame) -> list[str]:
    msgs = []
    sem_meta = df[(df["meta"] <= 0) & (~df["vago"])]
    if len(sem_meta):
        msgs.append(f"{len(sem_meta)} vendedor(es) sem meta: {', '.join(sem_meta['vendedor'].head(5))}.")
    vagos = df[df["vago"] & (df["realizado"] > 0)]
    if len(vagos):
        msgs.append(f"{len(vagos)} posição(ões) VAGO com venda registrada. Conferir a quem atribuir.")
    fora = df[(df["meta"] > 0) & (df["realizado"] > df["meta"] * 3)]
    if len(fora):
        msgs.append(f"{len(fora)} vendedor(es) com realizado acima de 3x a meta. Possível erro de base.")
    dup = df[df.duplicated("cod_vendedor", keep=False)]
    if len(dup):
        msgs.append(f"Código(s) de vendedor repetido(s): {', '.join(sorted(dup['cod_vendedor'].astype(str).unique()))}.")
    return msgs


def _moeda(v: float) -> str:
    return "R$ " + f"{v:,.0f}".replace(",", ".")


def _num(v: float) -> str:
    return f"{v:,.0f}".replace(",", ".")


def insights(df: pd.DataFrame, r: dict, faixas: list[Faixa], du_total: int, du_dec: int,
             unidade: str = "") -> list[str]:
    u = f" {unidade}" if unidade else ""
    linhas = [f"Realizado de {_num(r['realizado'])}{u} sobre meta de {_num(r['meta'])}{u} "
              f"({r['atingimento_pct']:.1f}%)."]

    if r["projecao_pct"] is not None and du_dec < du_total:
        tendencia = "a meta é batida" if r["projecao_pct"] >= 100 else "a meta não é batida"
        linhas.append(f"Ritmo: {du_dec} de {du_total} dias úteis decorridos. No ritmo atual, {tendencia} "
                      f"(projeção de {r['projecao_pct']:.1f}%).")
        if r["necessario_por_dia"] and r["projecao_pct"] < 100:
            linhas.append(f"Para bater a meta, são necessários {_num(r['necessario_por_dia'])}{u} por dia útil restante.")

    validos = df[(df["meta"] > 0) & (~df["vago"])]
    if len(validos) and faixas:
        primeira = min(f.minimo_pct for f in faixas)
        com_premio = int((validos["atingimento_pct"] >= primeira).sum())
        linhas.append(f"{com_premio} de {len(validos)} vendedores já estão em faixa de prêmio "
                      f"(a partir de {primeira:.0f}% da meta). Prêmio acumulado: {_moeda(r['premio_total'])}.")
        perto = validos[validos["falta_proxima_faixa"].notna() & (validos["falta_proxima_faixa"] > 0)
                        & (validos["falta_proxima_faixa"] <= validos["meta"] * 0.10)]
        if len(perto):
            nomes = ", ".join(perto.sort_values("falta_proxima_faixa")["vendedor"].head(3))
            linhas.append(f"{len(perto)} vendedor(es) a menos de 10% da meta para subir de faixa. "
                          f"Mais perto: {nomes}.")

    if "gerencia" in df.columns and df["gerencia"].nunique() > 1:
        g = por_grupo(df, "gerencia")
        linhas.append(f"Melhor gerência: {g.iloc[0]['gerencia']} ({g.iloc[0]['atingimento_pct']:.1f}%). "
                      f"Mais distante da meta: {g.iloc[-1]['gerencia']} ({g.iloc[-1]['atingimento_pct']:.1f}%).")
    return linhas


def situacao(pct: float, frac_decorrida: float) -> tuple[str, str, str]:
    """
    Classifica a campanha pelo ritmo: (rótulo, cor, fundo).
    Projeção = % atingido ÷ % dos dias úteis decorridos.
    """
    if pct >= 100:
        return "✅ Batida", "#15803d", "rgba(22,163,74,.12)"
    proj = pct / frac_decorrida if 0 < frac_decorrida < 1 else pct
    if proj >= 100:
        return "🟢 No ritmo", "#15803d", "rgba(22,163,74,.12)"
    if proj >= 85:
        return "🟡 Atenção", "#b45309", "rgba(217,119,6,.14)"
    return "🔴 Fora do ritmo", "#b91c1c", "rgba(220,38,38,.12)"


def contraste_texto(hex_cor: str) -> str:
    """Branco ou quase preto, conforme a luminância da cor de fundo."""
    h = hex_cor.lstrip("#")
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return "#1e293b" if (0.299 * r + 0.587 * g + 0.114 * b) > 160 else "#ffffff"


def fechamento(df: pd.DataFrame, campanha: str) -> pd.DataFrame:
    """Tabela para o financeiro: só quem tem prêmio a receber."""
    f = df[(df["premio"] > 0) & (~df["vago"])].copy()
    f.insert(0, "campanha", campanha)
    return f[["campanha", "gerencia", "equipe", "cod_vendedor", "vendedor", "meta", "realizado",
              "atingimento_pct", "premio"]].sort_values(["gerencia", "equipe", "vendedor"])
