"""
Compressor de PDF até um tamanho-alvo.

E-mails e sistemas só aceitam anexos até um limite (ex.: 20 MB no e-mail). Reduzir a qualidade "no chute"
ou estraga o arquivo, ou não chega no tamanho. Este script procura a MAIOR qualidade que ainda cabe no
limite, em etapas que vão da mais leve para a mais agressiva:

  Fase 0  Otimização estrutural: limpa objetos não usados e recomprime streams, sem perda.
  Fase 1  Reamostragem das imagens: busca binária entre níveis de DPI e qualidade JPEG. Texto preservado.
  Fase 2  Rasterização: transforma cada página em imagem. Último recurso, porque o texto deixa de ser
          selecionável. Só roda com --permitir-raster.
  Fase 3  Divisão: se nada coube, divide o PDF em partes que caibam no limite (--permitir-dividir).

Uso:
    python compressor.py arquivo.pdf --alvo-mb 2
    python compressor.py arquivo.pdf --alvo-mb 1 --permitir-raster --permitir-dividir
"""
from __future__ import annotations

import argparse
import io
import math
import os
import tempfile
from pathlib import Path
from typing import Callable

import pymupdf
from PIL import Image

# Níveis do mais leve (índice 0, melhor qualidade) para o mais agressivo
NIVEIS_IMAGEM = [(200, 85), (170, 80), (150, 75), (130, 70), (110, 65), (96, 60), (84, 55), (72, 50), (60, 45)]
NIVEIS_RASTER = [(150, 75), (130, 70), (110, 65), (96, 60), (84, 50), (72, 45)]
MARGEM = 0.97              # mira um pouco abaixo do limite, por segurança
MIN_BYTES_IMAGEM = 20_000  # imagens pequenas (ícones, logos) não valem o esforço


def mb(n_bytes: float) -> str:
    return f"{n_bytes / 1024 / 1024:.2f} MB"


def salvar_otimizado(doc: pymupdf.Document, destino: Path):
    doc.save(destino, garbage=4, deflate=True, deflate_images=True, deflate_fonts=True, clean=True)


# ---------------------------------------------------------------------------
# Geradores de versão comprimida
# ---------------------------------------------------------------------------
def estrutural(origem: Path, destino: Path):
    with pymupdf.open(origem) as doc:
        salvar_otimizado(doc, destino)


def reamostrar_imagens(origem: Path, destino: Path, dpi: int, qualidade: int):
    """Reduz cada foto para o DPI em que ela aparece na página e regrava em JPEG."""
    with pymupdf.open(origem) as doc:
        vistas = {}
        for pno, pagina in enumerate(doc):
            for img in pagina.get_images(full=True):
                xref, smask = img[0], img[1]
                largura_pol = max((r.width / 72 for r in pagina.get_image_rects(xref)), default=0)
                atual = vistas.get(xref)
                if atual is None or largura_pol > atual["largura_pol"]:
                    vistas[xref] = {"pno": pno, "smask": smask, "largura_pol": largura_pol}

        for xref, info in vistas.items():
            if info["smask"]:  # imagem com transparência: regravar em JPEG perderia a máscara
                continue
            extraida = doc.extract_image(xref)
            if not extraida or len(extraida["image"]) < MIN_BYTES_IMAGEM:
                continue
            imagem = Image.open(io.BytesIO(extraida["image"]))
            if imagem.mode in ("1", "P"):  # gráficos com poucas cores ficam piores em JPEG
                continue
            imagem = imagem.convert("RGB") if imagem.mode not in ("RGB", "L") else imagem
            if info["largura_pol"] > 0:
                largura_alvo = max(1, int(info["largura_pol"] * dpi))
                if imagem.width > largura_alvo:
                    altura = max(1, round(imagem.height * largura_alvo / imagem.width))
                    imagem = imagem.resize((largura_alvo, altura), Image.LANCZOS)
            buffer = io.BytesIO()
            imagem.save(buffer, "JPEG", quality=qualidade, optimize=True)
            if buffer.tell() < len(extraida["image"]) * 0.9:  # só troca se ganhar pelo menos 10%
                doc[info["pno"]].replace_image(xref, stream=buffer.getvalue())

        salvar_otimizado(doc, destino)


def rasterizar(origem: Path, destino: Path, dpi: int, qualidade: int):
    with pymupdf.open(origem) as doc, pymupdf.open() as saida:
        for pagina in doc:
            pix = pagina.get_pixmap(dpi=dpi)
            nova = saida.new_page(width=pagina.rect.width, height=pagina.rect.height)
            nova.insert_image(nova.rect, stream=pix.tobytes("jpeg", jpg_quality=qualidade))
        saida.save(destino, garbage=4, deflate=True)


# ---------------------------------------------------------------------------
# Busca binária pela melhor qualidade que cabe
# ---------------------------------------------------------------------------
def busca_binaria(niveis: list[tuple[int, int]], gerar: Callable[[Path, int, int], None], alvo: int,
                  pasta_tmp: Path, prefixo: str) -> tuple[Path | None, int]:
    """
    Os níveis estão ordenados do melhor para o pior. O tamanho cai conforme o índice sobe, então a busca
    binária acha o MENOR índice (melhor qualidade) que cabe no alvo testando ~log2(n) níveis, não todos.
    Retorna (arquivo, tentativas). Se nenhum nível coube, o arquivo é None.
    """
    esq, dir_, resultados = 0, len(niveis) - 1, {}
    while esq <= dir_:
        meio = (esq + dir_) // 2
        dpi, q = niveis[meio]
        destino = pasta_tmp / f"{prefixo}_{meio}.pdf"
        gerar(destino, dpi, q)
        tamanho = destino.stat().st_size
        resultados[meio] = (tamanho, destino)
        cabe = tamanho <= alvo
        print(f"   nível {meio} ({dpi} DPI, JPEG {q}): {mb(tamanho)} {'cabe' if cabe else 'acima do alvo'}")
        if cabe:
            dir_ = meio - 1   # cabe: tenta qualidade melhor
        else:
            esq = meio + 1    # não cabe: comprime mais
    cabem = [i for i, (t, _) in resultados.items() if t <= alvo]
    if cabem:
        return resultados[min(cabem)][1], len(resultados)
    return None, len(resultados)


def dividir(origem: Path, alvo: int, base_saida: Path) -> list[Path]:
    partes_necessarias = math.ceil(origem.stat().st_size / alvo)
    with pymupdf.open(origem) as doc:
        total = len(doc)
        if total < partes_necessarias:
            return []
        por_parte = math.ceil(total / partes_necessarias)
        saidas = []
        for i, inicio in enumerate(range(0, total, por_parte), start=1):
            with pymupdf.open() as parte:
                parte.insert_pdf(doc, from_page=inicio, to_page=min(inicio + por_parte, total) - 1)
                caminho = base_saida.with_name(f"{base_saida.stem}_parte{i}.pdf")
                parte.save(caminho, garbage=4, deflate=True)
                saidas.append(caminho)
        return saidas


# ---------------------------------------------------------------------------
# Fluxo principal
# ---------------------------------------------------------------------------
def comprimir(origem: Path, alvo_mb: float, saida: Path | None = None,
              permitir_raster: bool = False, permitir_dividir: bool = False) -> list[Path]:
    alvo = int(alvo_mb * 1024 * 1024 * MARGEM)
    saida = saida or origem.with_name(f"{origem.stem}_comprimido.pdf")
    print(f"{origem.name}: {mb(origem.stat().st_size)} -> alvo {mb(alvo)}")

    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        base = tmp / "estrutural.pdf"

        print("Fase 0: otimização estrutural")
        estrutural(origem, base)
        print(f"   {mb(base.stat().st_size)}")
        if base.stat().st_size <= alvo:
            os.replace(base, saida)
            return [saida]

        print("Fase 1: reamostragem das imagens (texto preservado)")
        achado, _ = busca_binaria(NIVEIS_IMAGEM, lambda d, dpi, q: reamostrar_imagens(base, d, dpi, q),
                                  alvo, tmp, "imagem")
        if achado:
            os.replace(achado, saida)
            return [saida]

        if permitir_raster:
            print("Fase 2: rasterização (o texto deixa de ser selecionável)")
            achado, _ = busca_binaria(NIVEIS_RASTER, lambda d, dpi, q: rasterizar(origem, d, dpi, q),
                                      alvo, tmp, "raster")
            if achado:
                os.replace(achado, saida)
                return [saida]

        if permitir_dividir:
            print("Fase 3: divisão em partes")
            partes = dividir(base, alvo, saida)
            if partes:
                return partes

    print("Não foi possível chegar ao tamanho-alvo. Tente --permitir-raster ou --permitir-dividir.")
    return []


def main():
    p = argparse.ArgumentParser(description="Comprime um PDF até caber em um tamanho máximo.")
    p.add_argument("pdf", type=Path)
    p.add_argument("--alvo-mb", type=float, required=True, help="tamanho máximo desejado, em MB")
    p.add_argument("--saida", type=Path)
    p.add_argument("--permitir-raster", action="store_true")
    p.add_argument("--permitir-dividir", action="store_true")
    a = p.parse_args()

    resultado = comprimir(a.pdf, a.alvo_mb, a.saida, a.permitir_raster, a.permitir_dividir)
    for arq in resultado:
        print(f"Gerado: {arq} ({mb(arq.stat().st_size)})")


if __name__ == "__main__":
    main()
