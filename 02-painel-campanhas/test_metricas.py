"""Testes das regras de cálculo. Rodar com: pytest"""
from datetime import date

import pandas as pd

import metricas as m


def test_pascoa_e_feriados_moveis():
    assert m.pascoa(2026) == date(2026, 4, 5)
    assert date(2026, 4, 3) in m.feriados_nacionais(2026)   # Sexta-feira Santa
    assert date(2026, 2, 17) in m.feriados_nacionais(2026)  # terça de Carnaval


def test_dias_uteis_ignoram_fim_de_semana_e_feriado():
    # Dezembro/2026: 23 dias de semana, menos o Natal (sexta, 25)
    assert len(m.dias_uteis(date(2026, 12, 1), date(2026, 12, 31))) == 22


def test_ritmo_conta_ate_ontem():
    total, decorridos = m.ritmo(date(2026, 12, 1), date(2026, 12, 31), date(2026, 12, 3))
    assert (total, decorridos) == (22, 2)


def test_premio_pega_a_maior_faixa_alcancada():
    faixas = [m.Faixa(80, 100), m.Faixa(100, 250), m.Faixa(120, 400)]
    assert m.premio_por_atingimento(79.9, faixas) == 0
    assert m.premio_por_atingimento(100, faixas) == 250
    assert m.premio_por_atingimento(135, faixas) == 400


def test_alertas_encontram_problemas_de_base():
    df = pd.DataFrame({
        "gerencia": ["G1"] * 4, "equipe": ["E1"] * 4,
        "cod_vendedor": ["1", "2", "2", "3"],
        "vendedor": ["ANA", "VAGO", "BRUNO", "CARLA"],
        "meta": [100, 100, 0, 100], "realizado": [50, 30, 10, 400],
    })
    texto = " ".join(m.alertas(m.preparar(df, [m.Faixa(100, 200)])))
    assert "sem meta" in texto and "VAGO" in texto and "3x" in texto and "repetido" in texto
