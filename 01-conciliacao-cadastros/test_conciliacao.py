"""Testes das regras principais. Rodar com: pytest"""
from conciliacao import remover_prefixo_operacional, similaridade, normalizar_nome


def test_remove_prefixo_operacional():
    assert remover_prefixo_operacional("SUP 104 Mariana Dias") == "MARIANA DIAS"
    assert remover_prefixo_operacional("VAGO 12.3 JOAO LIMA") == "JOAO LIMA"
    assert remover_prefixo_operacional("ANA SOUZA") == "ANA SOUZA"


def test_normaliza_acentos_e_espacos():
    assert normalizar_nome("  João   Conceição ") == "JOAO CONCEICAO"


def test_abreviacao_e_erro_de_digitacao_sao_a_mesma_pessoa():
    assert similaridade("ANA BARBOSA LIMA", "ANA B. LIMA") >= 0.8
    assert similaridade("LUCAS MARTINS FERREIRA", "LUCAS MARTINS FERRIERA") >= 0.8


def test_pessoas_diferentes_ficam_abaixo_do_limiar():
    assert similaridade("DIEGO ALMEIDA NUNES", "CARLA PEREIRA ALMEIDA") < 0.8
