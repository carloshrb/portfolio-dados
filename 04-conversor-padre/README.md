# Conversor Padre

Programa com janela que converte e comprime arquivos até caberem no limite de **20 MB** do anexo de e-mail, sem precisar pagar por nenhuma ferramenta.

> Fiz em casa e depois levei para o trabalho. O nome é uma piada: é um padre porque **converte** os arquivos.

## O que faz

Os arquivos vão para a pasta `Padre`, no Desktop. Na janela, você escolhe:

- **[1] Converter para PDF e aplicar compressão:** Word e PowerPoint viram PDF pelo próprio Office, e imagens também viram PDF. Se passar de 20 MB, o programa comprime.
- **[2] Apenas comprimir:** mantém a extensão original (PDF ou PowerPoint).

## Como comprime

A compressão vai da etapa mais leve para a mais agressiva e para assim que o arquivo cabe:

| Fase | O que faz |
|---|---|
| 0. Estrutural | Remove objetos não usados e recomprime fontes e streams, sem perda |
| 1. Busca binária | Reamostra as imagens para o DPI em que aparecem na página, testando 13 níveis de DPI e qualidade JPEG. O texto continua selecionável |
| 2. Rasterização | Transforma as páginas em imagem, também com busca binária (9 níveis) |
| 3. ZIP | Compacta sem perdas; se não bastar, combina a busca binária com o ZIP, medindo o tamanho já compactado |
| 4. Divisão | Pergunta se pode dividir o PDF em partes que caibam no limite; se não, entrega o melhor esforço em ZIP |

**Busca binária:** em vez de testar todos os níveis (cada teste regrava o arquivo inteiro), testa o do meio. Se coube, tenta qualidade melhor; se não coube, comprime mais. Assim acha o **melhor nível que cabe** com poucos testes.

No PowerPoint, a mesma ideia vale para as imagens dentro do `.pptx`, com 12 níveis de tamanho e qualidade.

**Cuidados:**
- não recomprime imagens pequenas, gráficos com poucas cores nem imagens com transparência, que ficariam piores em JPEG;
- só troca uma imagem se a nova versão for pelo menos 10% menor;
- mira 3% abaixo do limite, por segurança;
- os arquivos temporários ficam ocultos e são apagados no fim.

Uma janela **"Monitor de Compressão"** mostra a fase e o nível testado, e tem um botão para pular a etapa atual.

## Como rodar

Funciona no **Windows** com o Microsoft Office instalado, que é usado para converter Word e PowerPoint.

```bash
pip install pymupdf pillow pywin32 docx2pdf
python Converter.py
```

Para gerar o executável:

```bash
pip install pyinstaller
python gerar_icone.py                    # gera Padre_valido.ico a partir de um Padre.ico seu
pyinstaller "Conversor Padre.spec"       # gera dist/Conversor Padre.exe
```

O arquivo de ícone não vem no repositório: coloque um `Padre.ico` na pasta antes de gerar o executável.

## Ferramentas

Python, PyMuPDF, Pillow, Tkinter (janela e threads), pywin32 (PowerPoint pelo COM), docx2pdf e PyInstaller.
