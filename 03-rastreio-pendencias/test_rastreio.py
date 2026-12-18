"""Testes do de-para e das regras. Rodar com: pytest"""
from rastreio import compatibilidade, montar_de_para, motivo_nao_considerado


def test_sigla_casa_com_termo_por_extenso():
    assert compatibilidade("DISPLAY POLIONDAS DIA DAS CRIANCAS", "DY POLI DDC") >= 0.8
    assert compatibilidade("DISPLAY ARAMADO CHOCOLATES 5 BANDEJAS", "DY ARM CHOCOLATE 5B") >= 0.8


def test_produtos_diferentes_nao_casam():
    assert compatibilidade("DISPLAY BALCAO GOMAS 12 UN", "TORRE BISCOITO RECHEADO") < 0.5


def test_de_para_escolhe_o_material_certo():
    dp = montar_de_para(["DISPLAY TORRE BISCOITOS RECHEADOS", "DISPLAY BALCAO GOMAS 12 UN"],
                        ["TORRE BISCOITO RECHEADO", "DISPLAY BALCAO GOMA"])
    assert dict(zip(dp["produto_faturamento"], dp["material_app"])) == {
        "DISPLAY TORRE BISCOITOS RECHEADOS": "TORRE BISCOITO RECHEADO",
        "DISPLAY BALCAO GOMAS 12 UN": "DISPLAY BALCAO GOMA",
    }


def test_brindes_nao_exigem_foto():
    assert motivo_nao_considerado("BRINDE CAIXA DE SOM") is not None
    assert motivo_nao_considerado("DISPLAY BALCAO GOMAS") is None
