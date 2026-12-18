from PIL import Image

# Abre a imagem atual (pode ser Padre.ico, Padre.png ou Padre.jpg)
img = Image.open("Padre.ico").convert("RGBA")

# Cria uma tela quadrada transparente para não distorcer a proporção
lado = max(img.size)
quadrado = Image.new("RGBA", (lado, lado), (255, 255, 255, 0))
quadrado.paste(img, ((lado - img.width) // 2, (lado - img.height) // 2))

# Salva o verdadeiro formato ICO multi-resolução exigido pelo Windows/PyInstaller
tamanhos = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
quadrado.save("Padre_valido.ico", format="ICO", sizes=tamanhos)
print("Ícone multi-resolução gerado com sucesso!")