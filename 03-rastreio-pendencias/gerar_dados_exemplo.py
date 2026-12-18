"""
Gera dados FICTÍCIOS para o rastreio de displays.

Situação: a empresa fatura displays (expositores) e materiais de merchandising para os clientes.
Cada display entregue precisa ser fotografado instalado no ponto de venda, num aplicativo de fotos.
Os dois sistemas não conversam: o nome do produto é escrito de um jeito no faturamento e de outro no app.

Cria em dados_exemplo/:
  - faturamento.csv     pedidos faturados de materiais (cliente, pedido, data, produto, quantidade)
  - fotos_instalacao.csv registros de foto no app (cliente, data, material, com nomes abreviados)
  - clientes.csv         carteira: qual vendedor e equipe atendem cada cliente
"""
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

SEMENTE = 11
PASTA = Path(__file__).parent / "dados_exemplo"

# nome no faturamento -> como aparece no app de fotos
DISPLAYS = {
    "DISPLAY ARAMADO CHOCOLATES 5 BANDEJAS": "DY ARM CHOCOLATE 5B",
    "DISPLAY CHAO BALAS SORTIDAS ROUPAGEM PASCOA": "DP BALAS RPG PASCOA",
    "DISPLAY BALCAO GOMAS 12 UN": "DISPLAY BALCAO GOMA",
    "DISPLAY GANCHEIRA PIRULITOS 2026": "GANCHO PIRULITO",
    "DISPLAY POLIONDAS DIA DAS CRIANCAS": "DY POLI DDC",
    "DISPLAY TORRE BISCOITOS RECHEADOS": "TORRE BISCOITO RECHEADO",
}
BRINDES = ["BRINDE CAIXA DE SOM BLUETOOTH", "FLYERS CUPOM DESCONTO", "PCT C/ 20 CLIP STRIP"]

VENDEDORES = [("V01", "ANA LIMA", "EQUIPE A"), ("V02", "BRUNO DIAS", "EQUIPE A"), ("V03", "CARLA NUNES", "EQUIPE A"),
              ("V04", "DIEGO SOUZA", "EQUIPE B"), ("V05", "EDUARDA GOMES", "EQUIPE B"), ("V06", "FELIPE MARTINS", "EQUIPE B")]


def main():
    rng = random.Random(SEMENTE)
    PASTA.mkdir(exist_ok=True)

    clientes = []
    for i in range(1, 61):
        cod_v, nome_v, equipe = rng.choice(VENDEDORES)
        clientes.append({"cod_cliente": f"C{i:04d}", "nome_cliente": f"MERCADO EXEMPLO {i:02d}",
                         "cod_vendedor": cod_v, "vendedor": nome_v, "equipe": equipe})
    pd.DataFrame(clientes).to_csv(PASTA / "clientes.csv", index=False, sep=";")

    faturamento, fotos = [], []
    pedido = 50000
    inicio = date(2026, 1, 5)
    for _ in range(140):
        cli = rng.choice(clientes)["cod_cliente"]
        data_fat = inicio + timedelta(days=rng.randint(0, 300))
        pedido += 1
        if rng.random() < 0.12:
            faturamento.append({"cod_cliente": cli, "pedido": pedido, "data": data_fat.isoformat(),
                                "produto": rng.choice(BRINDES), "quantidade": 1})
            continue
        produto = rng.choice(list(DISPLAYS))
        qtd = rng.choice([1, 1, 1, 2])
        faturamento.append({"cod_cliente": cli, "pedido": pedido, "data": data_fat.isoformat(),
                            "produto": produto, "quantidade": qtd})
        # Quantas unidades foram fotografadas? A maioria sim, algumas faltam.
        fotografadas = qtd if rng.random() < 0.72 else rng.randint(0, qtd - 1)
        for _ in range(fotografadas):
            fotos.append({"cod_cliente": cli,
                          "data_foto": (data_fat + timedelta(days=rng.randint(1, 20))).isoformat(),
                          "material": DISPLAYS[produto]})

    # Fotos antigas (antes do corte), que devem ser ignoradas
    for _ in range(6):
        fotos.append({"cod_cliente": rng.choice(clientes)["cod_cliente"], "data_foto": "2025-11-20",
                      "material": rng.choice(list(DISPLAYS.values()))})
    # Fotos de material sem faturamento no período (display remanejado ou foto no cliente errado)
    faturados = {(f["cod_cliente"], f["produto"]) for f in faturamento}
    while sum(1 for f in fotos if f.get("_extra")) < 3:
        cli, prod = rng.choice(clientes)["cod_cliente"], rng.choice(list(DISPLAYS))
        if (cli, prod) not in faturados:
            fotos.append({"cod_cliente": cli, "data_foto": "2026-10-15", "material": DISPLAYS[prod], "_extra": True})
    fotos = [{k: v for k, v in f.items() if k != "_extra"} for f in fotos]

    pd.DataFrame(faturamento).to_csv(PASTA / "faturamento.csv", index=False, sep=";")
    pd.DataFrame(fotos).to_csv(PASTA / "fotos_instalacao.csv", index=False, sep=";")
    print(f"Dados de exemplo gerados em {PASTA}")


if __name__ == "__main__":
    main()
