"""
Gera planilhas FICTÍCIAS no mesmo formato das que o portal lê no dia a dia.

dados_exemplo/
    Arquivos Base/Banco Vendedores.xlsx            cadastro de vendedores (linha de título + cabeçalho na 2ª linha)
    Campanhas Trade - mês atual/
        Campanha Industria A - <Mês>.xlsx           aba ACOMP (acompanhamento), aba Mecânica (arte) e,
        ...                                         em algumas, aba "Meta Distribuidora" (gatilho coletivo)

Como nas planilhas reais: título antes do cabeçalho, linhas de gerente/supervisor misturadas com vendedores,
nomes com prefixo de equipe ("ACAP.A01 ANA LIMA"), posições VAGO, linha de TOTAL no fim e colunas de
nomes diferentes de uma campanha para outra (META/REALIZADO, META POSITIVAÇÃO/POSITIVADOS, CUPONS...).
Nomes, e-mails e indústrias são inventados.
"""
import io
import random
from calendar import monthrange
from datetime import date
from pathlib import Path

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill
from PIL import Image, ImageDraw, ImageFont

SEMENTE = 13
BASE = Path(__file__).parent / "dados_exemplo"
MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro",
         "Novembro", "Dezembro"]
NOMES = ["ANA", "BRUNO", "CARLA", "DIEGO", "EDUARDA", "FELIPE", "GABRIELA", "HUGO", "ISABELA", "JOAO",
         "KARINA", "LUCAS", "MARIANA", "NATAN", "OLIVIA", "PEDRO", "RAFAELA", "SAMUEL", "TATIANE", "VITOR"]
SOBRENOMES = ["ALMEIDA", "BARBOSA", "CARDOSO", "DIAS", "FERREIRA", "GOMES", "LIMA", "MARTINS", "NUNES",
              "OLIVEIRA", "PEREIRA", "RIBEIRO", "SANTOS", "SOUZA", "TEIXEIRA", "VIEIRA"]
GERENCIAS = {"ALIM GER CAPITAL": ("ACAP", ["ALIM CAPITAL SM 1", "ALIM CAPITAL MED 1"]),
             "ALIM GER SUL": ("ASUL", ["ALIM SUL KA 1", "ALIM SUL 2"]),
             "ALIM GER LAGOS": ("ALAG", ["ALIM LAGOS KA 1"]),
             "ALIM GER NORTE": ("ANOR", ["ALIM NORTE 1"])}

# Campanhas: colunas próprias, faixas da arte, gatilho coletivo e ritmo (quão bem estão indo)
CAMPANHAS = [
    {"ind": "Industria A", "cor": "#C8102E", "colunas": ("META", "REALIZADO"), "unid": "caixas", "meta": (40, 160),
     "faixas": [(80, 100), (100, 250), (120, 400)], "gatilho": 3000, "ritmo": 0.95},
    {"ind": "Industria B", "cor": "#0057B8", "colunas": ("META POSITIVAÇÃO", "POSITIVADOS"), "unid": "clientes",
     "meta": (15, 45), "faixas": [(90, 150), (110, 300)], "gatilho": None, "ritmo": 1.15},
    {"ind": "Industria C", "cor": "#00843D", "colunas": ("META CX", "VENDIDO CX"), "unid": "caixas", "meta": (20, 80),
     "faixas": [(100, 200)], "gatilho": 1200, "ritmo": 1.0},
    {"ind": "Industria D", "cor": "#6F4E37", "colunas": ("META", "REALIZADO"), "unid": "unidades", "meta": (100, 400),
     "faixas": [(100, 180), (115, 300)], "gatilho": None, "ritmo": 0.7},
]


def fonte(tam, negrito=False):
    for n in (["DejaVuSans-Bold.ttf", "arialbd.ttf"] if negrito else ["DejaVuSans.ttf", "arial.ttf"]):
        try:
            return ImageFont.truetype(n, tam)
        except OSError:
            pass
    return ImageFont.load_default()


def arte_mecanica(camp, inicio, fim) -> bytes:
    img = Image.new("RGB", (1200, 800), "white")
    d = ImageDraw.Draw(img)
    d.rectangle((0, 0, 1200, 170), fill=camp["cor"])
    d.text((60, 40), "CAMPANHA DE INCENTIVO", font=fonte(30), fill="white")
    d.text((60, 85), camp["ind"].upper(), font=fonte(52, True), fill="white")
    d.text((60, 210), f"Período: {inicio:%d/%m/%Y} a {fim:%d/%m/%Y}", font=fonte(30), fill="#1e293b")
    d.text((60, 260), f"Meta individual em {camp['unid']}. Prêmio pago por vendedor.", font=fonte(30), fill="#1e293b")
    if camp["gatilho"]:
        d.text((60, 305), "Prêmios liberados só se a distribuidora bater a meta coletiva.", font=fonte(26), fill="#b45309")
    y = 380
    for minimo, premio in camp["faixas"]:
        d.rounded_rectangle((60, y, 1140, y + 90), radius=18, outline=camp["cor"], width=4)
        d.text((95, y + 22), f"Atingiu {minimo}% da meta", font=fonte(36, True), fill="#1e293b")
        d.text((800, y + 22), f"R$ {premio},00", font=fonte(36, True), fill=camp["cor"])
        y += 115
    d.text((60, 760), "Vale o maior prêmio alcançado. Campanha fictícia, criada para demonstração.", font=fonte(20), fill="#64748b")
    buf = io.BytesIO()
    img.save(buf, "PNG")
    return buf.getvalue()


def montar_equipe(rng):
    pessoas, cod = [], 1100
    for ger, (pref, equipes) in GERENCIAS.items():
        pessoas.append({"cod": str(cod), "nome": f"{rng.choice(NOMES)} {rng.choice(SOBRENOMES)}", "categ": "GERENTE",
                        "ger": ger, "eq": ger, "pref": f"{pref}.GER"}); cod += 1
        for k, eq in enumerate(equipes, start=1):
            pessoas.append({"cod": str(cod), "nome": f"{rng.choice(NOMES)} {rng.choice(SOBRENOMES)}", "categ": "SUPERVISOR",
                            "ger": ger, "eq": eq, "pref": f"{pref}.S{k:02d}"}); cod += 1
            for v in range(1, rng.randint(5, 8)):
                vago = rng.random() < 0.06
                pessoas.append({"cod": str(cod), "nome": "VAGO" if vago else f"{rng.choice(NOMES)} {rng.choice(SOBRENOMES)}",
                                "categ": "VENDEDOR", "ger": ger, "eq": eq, "pref": f"{pref}.A{v:02d}"}); cod += 1
    return pessoas


def salvar_banco(pessoas):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Banco"
    ws.append(["Banco de Vendedores - Distribuidora Exemplo"])
    ws.append(["Gerencia", "Equipe", "CodVend", "Vend", "Categ", "Situacao", "Admissao", "E_mail"])
    for p in pessoas:
        email = "" if p["nome"] == "VAGO" else f"{p['nome'].split()[0].lower()}.{p['cod']}@distribuidora-exemplo.com"
        ws.append([p["ger"], p["eq"], int(p["cod"]), f"{p['pref']} {p['nome']}", p["categ"], "ATIVO", "01/03/2025", email])
    destino = BASE / "Arquivos Base" / "Banco Vendedores.xlsx"
    destino.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destino)


def salvar_campanha(camp, pessoas, rng, hoje, fracao):
    mes = MESES[hoje.month - 1]
    inicio, fim = date(hoje.year, hoje.month, 1), date(hoje.year, hoje.month, monthrange(hoje.year, hoje.month)[1])
    col_meta, col_real = camp["colunas"]
    faixas = sorted(camp["faixas"])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ACOMP"
    ws.append([f"ACOMPANHAMENTO CAMPANHA {camp['ind'].upper()} - {mes.upper()}"])
    ws.append([f"Atualizado até {hoje:%d/%m/%Y} (vendas até o dia anterior)"])
    ws.append([])
    cab = ["COD", "VENDEDOR", "EQUIPE", "CATEGORIA", "GERENCIA", col_meta, col_real, "% ATINGIDO", "PRÊMIO"]
    ws.append(cab)
    for c in ws[4]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=camp["cor"].lstrip("#"))
    total_meta = total_real = 0
    for p in pessoas:
        if p["categ"] != "VENDEDOR":
            ws.append([int(p["cod"]), f"{p['pref']} {p['nome']}", p["eq"], p["categ"], p["ger"], 0, 0, None, None])
            continue
        meta = 0 if rng.random() < 0.04 else rng.randint(*camp["meta"])
        real = max(0, round(meta * fracao * rng.gauss(camp["ritmo"], 0.25)))
        pct = real / meta if meta else None
        premio = 0
        for minimo, valor in faixas:
            if pct is not None and pct * 100 >= minimo:
                premio = valor
        total_meta += meta
        total_real += real
        ws.append([int(p["cod"]), f"{p['pref']} {p['nome']}", p["eq"], "VENDEDOR", p["ger"], meta, real, pct, premio])
        ws.cell(ws.max_row, 8).number_format = "0.0%"
    ws.append(["TOTAL", None, None, None, None, total_meta, total_real, total_real / total_meta if total_meta else None, None])

    mec = wb.create_sheet("Mecânica")
    figura = XLImage(io.BytesIO(arte_mecanica(camp, inicio, fim)))
    figura.width, figura.height = 600, 400
    mec.add_image(figura, "B2")

    if camp["gatilho"]:
        g = wb.create_sheet("Meta Distribuidora")
        g.append(["META", "REALIZADO"])
        g.append([camp["gatilho"], round(camp["gatilho"] * fracao * camp["ritmo"])])

    destino = BASE / "Campanhas Trade - mês atual" / f"Campanha {camp['ind']} - {mes}.xlsx"
    destino.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destino)


def dias_uteis_fracao(hoje):
    inicio, fim = date(hoje.year, hoje.month, 1), date(hoje.year, hoje.month, monthrange(hoje.year, hoje.month)[1])
    uteis = [date(hoje.year, hoje.month, d) for d in range(1, fim.day + 1) if date(hoje.year, hoje.month, d).weekday() < 5]
    return sum(1 for d in uteis if d < hoje) / len(uteis)


def main():
    rng = random.Random(SEMENTE)
    hoje = date.today()
    pessoas = montar_equipe(rng)
    salvar_banco(pessoas)
    fracao = dias_uteis_fracao(hoje)
    for camp in CAMPANHAS:
        salvar_campanha(camp, pessoas, rng, hoje, fracao)
    print(f"Banco de vendedores e {len(CAMPANHAS)} campanhas gerados em {BASE}")


if __name__ == "__main__":
    main()
