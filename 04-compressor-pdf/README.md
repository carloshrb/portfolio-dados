# Compressor de PDF até um tamanho-alvo

Reduz um PDF até caber em um limite de tamanho (por exemplo, os 20 MB de anexo do e-mail), procurando a **maior qualidade possível** dentro desse limite em vez de comprimir no chute.

> Versão recriada e simplificada de uma ferramenta que fiz no trabalho. O e-mail só aceita anexos de até 20 MB, e eu queria um jeito de contornar isso sempre, sem pagar por nenhum programa.

## Como funciona

O script passa por fases, da mais leve para a mais agressiva, e para assim que o arquivo cabe:

| Fase | O que faz | Perde qualidade? |
|---|---|---|
| 0. Estrutural | Remove objetos não usados e recomprime streams | Não |
| 1. Reamostragem | Reduz cada foto para o DPI em que ela aparece na página e regrava em JPEG | Só nas fotos; o texto continua selecionável |
| 2. Rasterização (opcional) | Transforma cada página em imagem | Sim; o texto deixa de ser selecionável |
| 3. Divisão (opcional) | Divide o PDF em partes que caibam no limite | Não |

### Busca binária

Nas fases 1 e 2 existem vários níveis de compressão, ordenados do melhor para o pior (por exemplo, 200 DPI/JPEG 85 até 60 DPI/JPEG 45). Testar todos seria lento, porque cada teste regrava o PDF inteiro. Como o tamanho cai conforme o nível piora, uma **busca binária** encontra o melhor nível que cabe testando cerca de log₂(n) níveis:

```
relatorio_exemplo.pdf: 9.11 MB -> alvo 1.45 MB
Fase 1: reamostragem das imagens (texto preservado)
   nível 4 (110 DPI, JPEG 65): 0.12 MB cabe
   nível 1 (170 DPI, JPEG 80): 0.45 MB cabe
   nível 0 (200 DPI, JPEG 85): 0.85 MB cabe
Gerado: relatorio_exemplo_comprimido.pdf (0.85 MB)
```

Foram 3 testes em vez de 9, e o resultado foi o nível de melhor qualidade, não o primeiro que coube.

### Outros cuidados

- Imagens com transparência, gráficos com poucas cores e ícones pequenos não são regravados, porque ficariam piores em JPEG.
- Uma imagem só é substituída se a nova versão for pelo menos 10% menor.
- O alvo fica 3% abaixo do limite, por segurança.

## Como rodar

```bash
pip install pymupdf pillow
python gerar_pdf_exemplo.py                                   # cria exemplo/relatorio_exemplo.pdf (~9 MB)
python compressor.py exemplo/relatorio_exemplo.pdf --alvo-mb 1.5
python compressor.py arquivo.pdf --alvo-mb 1 --permitir-raster --permitir-dividir
pytest
```

## Ferramentas

Python, PyMuPDF (leitura e escrita de PDF), Pillow (imagens), argparse e pytest.
