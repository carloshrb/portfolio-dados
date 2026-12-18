"""
Gera campanhas FICTÍCIAS para o painel.

Para cada campanha, cria em dados_exemplo/:
  - <campanha>.csv   uma linha por vendedor: gerência, equipe, código, nome, meta e realizado até ontem
  - <campanha>.json  a mecânica: período, unidade e faixas de premiação

Os resultados são proporcionais aos dias úteis já passados no mês atual, para a projeção fazer sentido
em qualquer dia em que o script rodar. Alguns problemas de base são colocados de propósito
(vendedor sem meta, posição VAGO com venda, código repetido) para mostrar os alertas de conferência.
"""
import json
import random
from calendar import monthrange
from datetime import date
from pathlib import Path

import pandas as pd
from PIL import Image, ImageDraw, ImageFont

from metricas import ritmo

SEMENTE = 7
PASTA = Path(__file__).parent / "dados_exemplo"

NOMES = ["ANA", "BRUNO", "CARLA", "DIEGO", "EDUARDA", "FELIPE", "GABRIELA", "HUGO", "ISABELA", "JOAO",
         "KARINA", "LUCAS", "MARIANA", "NATAN", "OLIVIA", "PEDRO", "RAFAELA", "SAMUEL", "TATIANE", "VITOR"]
SOBRENOMES = ["ALMEIDA", "BARBOSA", "CARDOSO", "DIAS", "FERREIRA", "GOMES", "LIMA", "MARTINS", "NUNES",
              "OLIVEIRA", "PEREIRA", "RIBEIRO", "SANTOS", "SOUZA", "TEIXEIRA", "VIEIRA"]

CAMPANHAS = [
    {"nome": "Biscoitos - Industria A", "unidade": "cx", "cor": "#C8102E", "meta": (40, 160),
     "faixas": [{"minimo_pct": 80, "premio": 100}, {"minimo_pct": 100, "premio": 250}, {"minimo_pct": 120, "premio": 400}]},
    {"nome": "Bebidas - Industria B", "unidade": "un", "cor": "#0057B8", "meta": (300, 900),
     "faixas": [{"minimo_pct": 90, "premio": 150}, {"minimo_pct": 110, "premio": 300}]},
    {"nome": "Higiene - Industria C", "unidade": "cx", "cor": "#00843D", "meta": (20, 80),
     "faixas": [{"minimo_pct": 100, "premio": 200}]},
    {"nome": "Cafe - Industria D", "unidade": "cx", "cor": "#6F4E37", "meta": (30, 90), "ritmo": 0.7,
     "faixas": [{"minimo_pct": 100, "premio": 180}, {"minimo_pct": 115, "premio": 300}]},
    {"nome": "Laticinios - Industria E", "unidade": "un", "cor": "#F2A900", "meta": (200, 500), "ritmo": 1.25,
     "faixas": [{"minimo_pct": 95, "premio": 120}]},
]


def fonte(tamanho, negrito=False):
    nomes = ["DejaVuSans-Bold.ttf" if negrito else "DejaVuSans.ttf", "arialbd.ttf" if negrito else "arial.ttf"]
    for n in nomes:
        try:
            return ImageFont.truetype(n, tamanho)
        except OSError:
            continue
    return ImageFont.load_default()


def desenhar_arte(camp, inicio, fim, destino):
    """Arte fictícia da mecânica, no estilo das que as indústrias mandam. É o que a IA lê."""
    cor = camp["cor"]
    img = Image.new("RGB", (1200, 800), "white")
    d = ImageDraw.Draw(img)
    d.rectangle((0, 0, 1200, 170), fill=cor)
    d.text((60, 40), "CAMPANHA DE INCENTIVO", font=fonte(30), fill="white")
    d.text((60, 85), camp["nome"].upper(), font=fonte(52, True), fill="white")
    d.text((60, 210), f"Período: {inicio:%d/%m/%Y} a {fim:%d/%m/%Y}", font=fonte(30), fill="#1e293b")
    unidade = {"cx": "caixas", "un": "unidades"}[camp["unidade"]]
    d.text((60, 260), f"Meta individual em {unidade}. Prêmio pago por vendedor.", font=fonte(30), fill="#1e293b")
    d.text((60, 340), "BATEU, GANHOU!", font=fonte(40, True), fill=cor)
    y = 410
    for f in camp["faixas"]:
        d.rounded_rectangle((60, y, 1140, y + 90), radius=18, outline=cor, width=4)
        d.text((95, y + 22), f"Atingiu {f['minimo_pct']}% da meta", font=fonte(36, True), fill="#1e293b")
        valor = f"R$ {f['premio']:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        d.text((800, y + 22), valor, font=fonte(36, True), fill=cor)
        y += 115
    d.text((60, 760), "Vale o maior prêmio alcançado. Campanha fictícia, criada para demonstração.",
           font=fonte(20), fill="#64748b")
    img.save(destino)


def montar_equipe(rng):
    linhas, cod = [], 200
    for g in ["GERENCIA NORTE", "GERENCIA SUL", "GERENCIA LESTE"]:
        for e in range(1, 3):
            equipe = f"{g.split()[1]} {e}"
            for _ in range(rng.randint(5, 7)):
                nome = f"{rng.choice(NOMES)} {rng.choice(SOBRENOMES)}"
                linhas.append({"gerencia": g, "equipe": equipe, "cod_vendedor": str(cod), "vendedor": nome})
                cod += 1
    return linhas


def main():
    rng = random.Random(SEMENTE)
    PASTA.mkdir(exist_ok=True)
    hoje = date.today()
    inicio, fim = date(hoje.year, hoje.month, 1), date(hoje.year, hoje.month, monthrange(hoje.year, hoje.month)[1])
    du_total, du_dec = ritmo(inicio, fim, hoje)
    fracao = du_dec / du_total if du_total else 1
    equipe = montar_equipe(rng)

    for i, camp in enumerate(CAMPANHAS):
        linhas = []
        for pessoa in equipe:
            meta = rng.randint(*camp["meta"])
            desempenho = rng.gauss(camp.get("ritmo", 1.0), 0.25)  # >1 vende acima do ritmo necessário
            realizado = max(0, round(meta * fracao * desempenho))
            linhas.append({**pessoa, "meta": meta, "realizado": realizado})

        # Problemas de base, de propósito, para os alertas
        if i == 0:
            linhas[3]["meta"] = 0
            linhas[8]["vendedor"] = "VAGO"
            linhas.append(dict(linhas[10]))  # código repetido
        if i == 1:
            linhas[5]["realizado"] = linhas[5]["meta"] * 4

        nome_arquivo = camp["nome"].lower().replace(" - ", "_").replace(" ", "_")
        pd.DataFrame(linhas).to_csv(PASTA / f"{nome_arquivo}.csv", index=False, sep=";")
        mecanica = {"campanha": camp["nome"], "inicio": inicio.isoformat(), "fim": fim.isoformat(),
                    "unidade": camp["unidade"], "cor": camp["cor"], "faixas": camp["faixas"]}
        desenhar_arte(camp, inicio, fim, PASTA / f"{nome_arquivo}.png")
        (PASTA / f"{nome_arquivo}.json").write_text(json.dumps(mecanica, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"{len(CAMPANHAS)} campanhas geradas em {PASTA} ({du_dec} de {du_total} dias úteis decorridos)")


if __name__ == "__main__":
    main()
