"""
Gera arquivos FICTÍCIOS no mesmo formato das bases reais do rastreio de displays.

dados_exemplo/
    BI/BI_displays.xlsx        abas "Base" (pedidos faturados), "Base Clientes" (carteira) e "Produtos Industria"
    AppFotos/Relatorio.xlsx    capturas (fotos) feitas pela equipe de merchandising no aplicativo

Situações colocadas de propósito para exercitar as regras do script:
  - nomes diferentes entre faturamento e app ("DISPLAY ARAMADO CHOCOLATE" x "DY ARM CHOCOLATE");
  - Halloween x Dia das Crianças, que não podem casar entre si;
  - foto tirada ANTES do pedido (não vale);
  - brindes e materiais pequenos (não são cobrados);
  - CNPJ com mais de um cadastro na carteira (regra de desempate pela equipe dedicada);
  - pedido "guarda-chuva" que precisa ser dividido entre lojas (REGRAS_PEDIDO);
  - foto em cliente sem pedido no período.
CNPJs, nomes e códigos são inventados.
"""
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

SEMENTE = 77
BASE = Path(__file__).parent / "dados_exemplo"

# Produto no faturamento (BI) -> como aparece no aplicativo de fotos
DISPLAYS = {
    (5001, "DISPLAY ARAMADO CHOCOLATE 2026"): "DY ARM CHOCOLATE",
    (5002, "DISPLAY POLIONDAS DIA DAS CRIANCAS"): "DP POLI DDC",
    (5003, "DISPLAY POLIONDAS HALLOWEEN"): "DP POLI HLW",
    (5004, "DISPLAY CHAO ROUPAGEM PASCOA"): "DY RPG PASCOA CHAO",
    (5005, "DISPLAY GANCHOS PIRULITO"): "DY GANCHO PIRULITO",
    (5006, "DISPLAY BALCAO DUPLA FACE GOMAS"): "DY BALCAO DUPLA FACE GOMAS",
}
BRINDES = [(6001, "BRINDE CAIXA DE SOM BLUETOOTH A PROVA D AGUA"), (6002, "FLYERS CUPOM INDUSTRIA"),
           (6003, "PCT C/ 20 CLIP STRIP INDUSTRIA")]
VARIACAO_NF = {5001: "DY ARAMADO CHOC 5 BANDEJAS NF", 5006: "DISPLAY BALCAO 2 FACES GOMAS"}

VENDEDORES = [("A01", "ANA LIMA", "ALIM CAPITAL SM 1", "GER CAPITAL"),
              ("A02", "BRUNO DIAS", "ALIM CAPITAL MED 1", "GER CAPITAL"),
              ("A05", "CARLA NUNES", "ALIM CAPITAL 3", "GER CAPITAL"),
              ("B01", "DIEGO SOUZA", "ALIM SUL KA 1", "GER SUL"),
              ("B02", "EDUARDA GOMES", "ALIM SUL 2", "GER SUL"),
              ("C01", "FELIPE MARTINS", "ALIM LAGOS KA 1", "GER LAGOS")]


def cnpj_ficticio(i):
    return f"99{i:06d}0001{i % 100:02d}"


def main():
    rng = random.Random(SEMENTE)
    (BASE / "BI").mkdir(parents=True, exist_ok=True)
    (BASE / "AppFotos").mkdir(parents=True, exist_ok=True)

    # Carteira de clientes
    clientes = []
    for i in range(1, 46):
        v = rng.choice(VENDEDORES)
        clientes.append({"CNPJ": cnpj_ficticio(i), "Gerencia": v[3], "Equipe": v[2], "Cod Vend": v[0], "Vendedor": v[1],
                         "Cod Clien": str(1000 + i), "Cliente": f"MERCADO EXEMPLO {i:02d}"})
    # CNPJ com dois cadastros: a regra de desempate deve preferir a equipe dedicada
    extra = dict(clientes[5]); extra.update({"Equipe": "ALIM SUL 2", "Cod Vend": "B02", "Vendedor": "EDUARDA GOMES"})
    clientes.append(extra)
    df_clientes = pd.DataFrame(clientes)

    # Pedidos faturados e fotos
    pedidos, fotos = [], []
    num, ident = 800000, 1
    inicio = date(2026, 2, 1)
    for _ in range(120):
        cli = rng.choice(clientes[:45])
        num += 1
        data_ped = inicio + timedelta(days=rng.randint(0, 280))
        if rng.random() < 0.12:
            cod, prod = rng.choice(BRINDES)
            qtd, mat_foto = 1, None
        else:
            (cod, prod), mat_foto = rng.choice(list(DISPLAYS.items()))
            qtd = rng.choice([1, 1, 2])
        pedidos.append({"Código Vendedor": cli["Cod Vend"], "Vendedor": cli["Vendedor"], "Sup Código": cli["Equipe"],
                        "Cod Gerente": cli["Gerencia"], "Código Cliente": cli["Cod Clien"], "Nome": cli["Cliente"],
                        "CNPJ CPF": cli["CNPJ"], "Pedido": num, "Data Pedido": data_ped.strftime("%d/%m/%Y"),
                        "Data Faturamento": (data_ped + timedelta(days=1)).strftime("%d/%m/%Y"), "Etapa do Pedido": "FATURADO",
                        "Data Entrega": (data_ped + timedelta(days=3)).strftime("%d/%m/%Y"), "Tipo Pedido": "BONIFICACAO",
                        "Código Produto": cod, "Produto": prod,
                        "Grupo de Destaque": "PROMOTORES - ROTEIRO" if rng.random() < 0.4 else "",
                        "Fat Qtd UN Est": qtd})
        if mat_foto is None:
            continue
        r = rng.random()
        if r < 0.65:
            dias = rng.randint(2, 25)               # foto depois da entrega: escaneado
        elif r < 0.75:
            dias = -rng.randint(5, 40)              # foto antiga, antes do pedido: não vale
        elif r < 0.82:
            troca = {"DP POLI DDC": "DP POLI HLW", "DP POLI HLW": "DP POLI DDC"}
            mat_foto = troca.get(mat_foto, "DY GANCHO PIRULITO")  # material divergente
            dias = rng.randint(2, 25)
        else:
            continue                                # sem foto: faltante
        fotos.append({"Identificador": ident, "CNPJ": cli["CNPJ"], "Material": mat_foto, "Localização": "Loja",
                      "status": "Aprovado", "Data de Captura": (data_ped + timedelta(days=dias)).strftime("%d/%m/%Y")})
        ident += 1

    # Pedido guarda-chuva (regra REGRAS_PEDIDO do script): faturado num cliente, entregue em três lojas
    pedidos.append({**pedidos[0], "Pedido": 900001, "Código Cliente": clientes[0]["Cod Clien"], "Nome": clientes[0]["Cliente"],
                    "CNPJ CPF": clientes[0]["CNPJ"], "Código Produto": 5001, "Produto": "DISPLAY ARAMADO CHOCOLATE 2026",
                    "Fat Qtd UN Est": 4})
    for c in (clientes[2], clientes[3]):
        fotos.append({"Identificador": ident, "CNPJ": c["CNPJ"], "Material": "DY ARM CHOCOLATE", "Localização": "Loja",
                      "status": "Aprovado", "Data de Captura": "20/11/2026"})
        ident += 1
    # Foto em cliente sem pedido no período e foto de 2025 (fora do corte)
    fotos.append({"Identificador": ident, "CNPJ": cnpj_ficticio(44), "Material": "DY GANCHO PIRULITO", "Localização": "Loja",
                  "status": "Aprovado", "Data de Captura": "10/10/2026"})
    fotos.append({"Identificador": ident + 1, "CNPJ": cnpj_ficticio(7), "Material": "DY ARM CHOCOLATE", "Localização": "Loja",
                  "status": "Aprovado", "Data de Captura": "15/12/2025"})

    produtos = [{"Código Produto": c, "Produto": p, "Descrição NF": VARIACAO_NF.get(c, "")} for (c, p) in DISPLAYS]

    def com_titulo(df, titulo):
        topo = pd.DataFrame([[titulo] + [None] * (df.shape[1] - 1), [None] * df.shape[1]])
        return pd.concat([topo, pd.DataFrame([df.columns.tolist()] + df.values.tolist())], ignore_index=True)

    with pd.ExcelWriter(BASE / "BI" / "BI_displays.xlsx", engine="openpyxl") as w:
        com_titulo(pd.DataFrame(pedidos), "Pedidos de materiais - Industria B").to_excel(w, sheet_name="Base", index=False, header=False)
        com_titulo(df_clientes, "Carteira de clientes").to_excel(w, sheet_name="Base Clientes", index=False, header=False)
        com_titulo(pd.DataFrame(produtos), "Cadastro de produtos").to_excel(w, sheet_name="Produtos Industria", index=False, header=False)
    pd.DataFrame(fotos).to_excel(BASE / "AppFotos" / "Relatorio_capturas.xlsx", index=False)
    print(f"Arquivos de exemplo gerados em {BASE}")


if __name__ == "__main__":
    main()
