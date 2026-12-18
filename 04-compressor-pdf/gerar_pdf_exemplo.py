"""
Gera um PDF de exemplo pesado (texto + fotos em alta resolução) para testar o compressor.
As "fotos" são gradientes com ruído gerados na hora: nenhuma imagem real é usada.
"""
import io
import random
from pathlib import Path

import pymupdf
from PIL import Image, ImageDraw, ImageFilter

SAIDA = Path(__file__).parent / "exemplo" / "relatorio_exemplo.pdf"


def foto_sintetica(seed: int, largura=2400, altura=1600) -> bytes:
    rng = random.Random(seed)
    img = Image.radial_gradient("L").resize((largura, altura)).convert("RGB")
    desenho = ImageDraw.Draw(img)
    for _ in range(60):
        x, y, r = rng.randrange(largura), rng.randrange(altura), rng.randrange(40, 300)
        cor = tuple(rng.randrange(256) for _ in range(3))
        desenho.ellipse((x - r, y - r, x + r, y + r), fill=cor)
    img = img.filter(ImageFilter.GaussianBlur(3))
    ruido = Image.effect_noise((largura, altura), 40).convert("RGB")
    img = Image.blend(img, ruido, 0.15)
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=95)
    return buf.getvalue()


def main():
    SAIDA.parent.mkdir(exist_ok=True)
    doc = pymupdf.open()
    for i in range(6):
        pagina = doc.new_page()
        pagina.insert_text((50, 60), f"Relatório de exemplo - página {i + 1}", fontsize=18)
        pagina.insert_text((50, 90), "Texto continua selecionável depois da compressão das imagens.", fontsize=11)
        pagina.insert_image(pymupdf.Rect(50, 110, 545, 440), stream=foto_sintetica(i))
    doc.save(SAIDA)
    print(f"Gerado {SAIDA} ({SAIDA.stat().st_size / 1024 / 1024:.2f} MB)")


if __name__ == "__main__":
    main()
