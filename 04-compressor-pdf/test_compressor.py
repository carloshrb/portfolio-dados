"""Testa a busca binária com um gerador falso, sem precisar de PDF. Rodar com: pytest"""
from compressor import busca_binaria

TAMANHOS = [900, 700, 520, 400, 310, 250, 200, 160, 120]  # do melhor para o pior nível


def gerador_falso(chamados):
    def gerar(destino, dpi, q):
        nivel = [n for n, (d, qq) in enumerate(NIVEIS) if (d, qq) == (dpi, q)][0]
        chamados.append(nivel)
        destino.write_bytes(b"x" * TAMANHOS[nivel])
    return gerar


NIVEIS = [(i, i) for i in range(len(TAMANHOS))]


def test_escolhe_a_melhor_qualidade_que_cabe(tmp_path):
    chamados = []
    arq, tentativas = busca_binaria(NIVEIS, gerador_falso(chamados), 450, tmp_path, "t")
    assert arq.stat().st_size == 400          # nível 3: o primeiro que cabe em 450
    assert tentativas < len(NIVEIS)           # não testou todos os níveis


def test_retorna_none_quando_nada_cabe(tmp_path):
    arq, _ = busca_binaria(NIVEIS, gerador_falso([]), 50, tmp_path, "t")
    assert arq is None
