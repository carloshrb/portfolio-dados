import glob
import io
import os
import shutil
import zipfile
import math
import threading
import queue
import ctypes
import tkinter as tk
from tkinter import messagebox
import pythoncom
import win32com.client
from docx2pdf import convert
from PIL import Image
import pymupdf

# ----------------------------------------------------------------------------
# Configurações Dinâmicas (Preparação para .exe)
# ----------------------------------------------------------------------------
DESKTOP_PATH = os.path.join(os.environ["USERPROFILE"], "Desktop")
DIRETORIO_ORIGEM = os.path.join(DESKTOP_PATH, "Padre")

LIMITE_BYTES = 20 * 1024 * 1024  
MARGEM = 0.97  
SUFIXO_SAIDA = "_comprimido"  

NIVEIS_PPTX = [
    (3000, 85), (2700, 83), (2400, 80), (2200, 78), (2000, 75),
    (1800, 73), (1600, 70), (1500, 68), (1400, 65), (1300, 63),
    (1200, 60), (1100, 58)
]

NIVEIS_PDF = [
    (300, 85), (270, 83), (250, 80), (230, 78), (210, 75),
    (190, 73), (170, 70), (160, 68), (150, 65), (140, 63),
    (130, 60), (120, 58), (110, 55)
]

NIVEIS_RASTER = [
    (300, 85), (250, 80), (220, 78), (200, 75), (180, 72),
    (160, 70), (150, 66), (140, 63), (130, 60)
]

PISO_PDF = len(NIVEIS_PDF) - 1
PISO_PPTX = len(NIVEIS_PPTX) - 1
PISO_RASTER = len(NIVEIS_RASTER) - 1

PERMITIR_RASTERIZACAO = True
PERMITIR_ZIP = True
MIN_BYTES_IMAGEM = 150 * 1024  
MAX_CORES_GRAFICO = 256  

# ----------------------------------------------------------------------------
# Arquitetura GUI e Multithreading Segura
# ----------------------------------------------------------------------------
gui_queue = queue.Queue()

class GUIController:
    def __init__(self, root):
        self.root = root
        self.root.withdraw()
        self.janela_monitor = None
        self.pular_flag = False
        self.lbl_fase = None
        self.lbl_status = None
        self.btn_pular = None
        self.root.after(100, self.checar_fila)
        
    def checar_fila(self):
        while not gui_queue.empty():
            comando, args = gui_queue.get()
            if comando == "ABRIR_MONITOR":
                self.abrir_monitor(args)
            elif comando == "FECHAR_MONITOR":
                if self.janela_monitor:
                    self.janela_monitor.destroy()
                    self.janela_monitor = None
            elif comando == "ATUALIZAR_FASE":
                if self.lbl_fase: self.lbl_fase.config(text=args)
            elif comando == "ATUALIZAR_STATUS":
                if self.lbl_status: self.lbl_status.config(text=args)
            elif comando == "RESET_BOTAO_PULO":
                if self.btn_pular: self.btn_pular.config(text="PULAR ETAPA ATUAL", state=tk.NORMAL)
            elif comando == "MENSAGEM_FINAL":
                messagebox.showinfo("Processo Concluído", "Todos os arquivos na pasta 'Padre' foram convertidos.")
            elif comando == "ENCERRAR_APP":
                self.root.quit()
        self.root.after(100, self.checar_fila)
        
    def abrir_monitor(self, nome_arquivo):
        self.pular_flag = False
        if self.janela_monitor: self.janela_monitor.destroy()
        self.janela_monitor = tk.Toplevel(self.root)
        self.janela_monitor.title("Monitor de Compressão")
        
        largura, altura = 450, 150
        x = (self.janela_monitor.winfo_screenwidth() // 2) - (largura // 2)
        y = (self.janela_monitor.winfo_screenheight() // 2) - (altura // 2) + 200
        self.janela_monitor.geometry(f"{largura}x{altura}+{x}+{y}")
        self.janela_monitor.attributes('-topmost', True)
        self.janela_monitor.resizable(False, False)
        self.janela_monitor.protocol("WM_DELETE_WINDOW", self.acionar_pulo)
        
        tk.Label(self.janela_monitor, text=f"Processando: {nome_arquivo}", font=("Arial", 10, "bold"), wraplength=430).pack(pady=5)
        self.lbl_fase = tk.Label(self.janela_monitor, text="Iniciando...", font=("Arial", 9, "italic"))
        self.lbl_fase.pack()
        self.lbl_status = tk.Label(self.janela_monitor, text="Aguarde...", font=("Arial", 10))
        self.lbl_status.pack(pady=5)
        self.btn_pular = tk.Button(self.janela_monitor, text="PULAR ETAPA ATUAL", bg="#ff9999", font=("Arial", 9, "bold"), command=self.acionar_pulo)
        self.btn_pular.pack(pady=5)

    def acionar_pulo(self):
        self.pular_flag = True
        print("   - [BOTÃO] Pular etapa acionado pelo usuário.")
        if self.btn_pular: self.btn_pular.config(text="INTERROMPENDO...", state=tk.DISABLED)
        if self.lbl_status: self.lbl_status.config(text="Abortando etapa após gravação de disco...")

app_gui = None 

# ----------------------------------------------------------------------------
# Utilidades e Ocultação de Arquivos no Windows
# ----------------------------------------------------------------------------
def _ocultar(caminho):
    """Torna arquivos temporários invisíveis para não confundir o usuário."""
    try:
        if os.path.exists(caminho):
            ctypes.windll.kernel32.SetFileAttributesW(caminho, 2)
    except Exception:
        pass

def _desocultar(caminho):
    """Revela o arquivo caso ele seja o vencedor e torne-se o definitivo."""
    try:
        if os.path.exists(caminho):
            ctypes.windll.kernel32.SetFileAttributesW(caminho, 128)
    except Exception:
        pass

def mb(caminho_ou_bytes):
    if isinstance(caminho_ou_bytes, (int, float)): return caminho_ou_bytes / 1024 / 1024
    return os.path.getsize(caminho_ou_bytes) / 1024 / 1024

def _salvar_otimizado(doc, destino):
    doc.save(destino, garbage=4, deflate=True, deflate_images=True, deflate_fonts=True, clean=True)

def _caminho_saida(caminho, extensao=None):
    base, ext = os.path.splitext(caminho)
    return f"{base}{SUFIXO_SAIDA}{extensao or ext}"

def _remover(caminho):
    try:
        if caminho and os.path.exists(caminho): os.remove(caminho)
    except OSError:
        pass

def _limpar_residuos(base):
    for padrao in ("_busca_n*", "_raster_n*", "_estrutural.*"):
        for p in glob.glob(glob.escape(base) + padrao):
            _remover(p)

def _zipar(caminho_arquivo, caminho_zip, nome_interno):
    with zipfile.ZipFile(caminho_zip, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        z.write(caminho_arquivo, arcname=nome_interno)

def _medir_arquivo(caminho):
    return os.path.getsize(caminho)

def _medir_zip(caminho):
    tmp = caminho + ".medida.zip"
    try:
        _zipar(caminho, tmp, os.path.basename(caminho))
        _ocultar(tmp)
        return os.path.getsize(tmp)
    finally:
        _remover(tmp)

def fatiar_pdf_dinamico(caminho_pdf_origem, caminho_saida_base):
    tamanho_atual = os.path.getsize(caminho_pdf_origem)
    alvo_fatia = LIMITE_BYTES * MARGEM  
    num_fatias = math.ceil(tamanho_atual / alvo_fatia)
    
    doc = pymupdf.open(caminho_pdf_origem)
    total_paginas = len(doc)
    
    if total_paginas < num_fatias:
        print(f"   - [FATIAMENTO] Impossível gerar {num_fatias} partes para {total_paginas} páginas.")
        doc.close()
        return False
        
    paginas_por_fatia = math.ceil(total_paginas / num_fatias)
    print(f"   - [FATIAMENTO] Dividindo {mb(tamanho_atual):.2f} MB em {num_fatias} partes ({paginas_por_fatia} pág/parte).")
    
    for i in range(num_fatias):
        inicio = i * paginas_por_fatia
        fim = min(inicio + paginas_por_fatia - 1, total_paginas - 1)
        if inicio > total_paginas - 1: break
            
        doc_fatia = pymupdf.open()
        doc_fatia.insert_pdf(doc, from_page=inicio, to_page=fim)
        
        caminho_fatia = f"{caminho_saida_base}_Parte{i+1}.pdf"
        doc_fatia.save(caminho_fatia, garbage=4, deflate=True)
        doc_fatia.close()
        print(f"     -> Gerado: {os.path.basename(caminho_fatia)} ({mb(caminho_fatia):.2f} MB)")
        
    doc.close()
    return True

def popup_decisao_fatiar(nome_arquivo, e_pdf=True):
    resultado = [None]
    evento_concluido = threading.Event()
    
    def exibir_popup():
        janela = tk.Toplevel(app_gui.root)
        janela.withdraw()
        janela.attributes('-topmost', True)
        if e_pdf:
            msg = (f"O arquivo '{nome_arquivo}' não atingiu 20MB nem no ZIP final.\n\n"
                   "Deseja aplicar o fatiamento Inteligente no PDF para garantir o mínimo de e-mails possíveis?\n"
                   "(Sim = Fatiar / Não = Reter ZIP único grande)")
        else:
            msg = (f"A apresentação '{nome_arquivo}' não atingiu 20MB.\n\n"
                   "PPTX não permite fatiamento seguro. Manter o arquivo ZIP de Melhor Esforço retido?\n"
                   "(Sim = Manter ZIP / Não = Apagar arquivo)")
        
        resposta = messagebox.askyesno("Resolução Requerida", msg, parent=janela)
        janela.destroy()
        resultado[0] = resposta
        evento_concluido.set()

    app_gui.root.after(0, exibir_popup)
    evento_concluido.wait()
    return resultado[0]

# ----------------------------------------------------------------------------
# Busca binária genérica
# ----------------------------------------------------------------------------
def busca_binaria(niveis, gerar, alvo, descrever, base, ext, resultados, medir=_medir_arquivo, rotulo=""):
    esq, dir_ = 0, len(niveis) - 1
    while esq <= dir_:
        if app_gui and app_gui.pular_flag:
            app_gui.pular_flag = False
            print("   - [INTERRUPÇÃO] Etapa pulada antes do próximo teste.")
            gui_queue.put(("RESET_BOTAO_PULO", ""))
            break

        meio = (esq + dir_) // 2
        print(f"   - Testando Nível {meio} ({descrever(niveis[meio])}){rotulo}...")
        gui_queue.put(("ATUALIZAR_STATUS", f"Testando Nível {meio} (Gravando...)"))
            
        destino = f"{base}_n{meio}{ext}"
        if not os.path.exists(destino):
            gerar(destino, niveis[meio])
            _ocultar(destino)
            
        tamanho = medir(destino)
        resultados[meio] = (tamanho, destino)
        desc = f"Nível {meio} ({descrever(niveis[meio])}): {mb(tamanho):.2f} MB{rotulo}"
        gui_queue.put(("ATUALIZAR_STATUS", desc))
            
        if tamanho <= alvo:
            print(f"     -> {desc} [OK: cabe no alvo, tentando mais qualidade]")
            dir_ = meio - 1  
        else:
            print(f"     -> {desc} [ACIMA: acima de {mb(alvo):.2f} MB, comprimindo mais]")
            esq = meio + 1  

        if app_gui and app_gui.pular_flag:
            app_gui.pular_flag = False
            print("   - [INTERRUPÇÃO] Etapa pulada após o teste.")
            gui_queue.put(("RESET_BOTAO_PULO", ""))
            break

    cabem = [i for i, (t, _) in resultados.items() if t <= alvo]
    if cabem:
        i = min(cabem)  
        return i, resultados[i][0], resultados[i][1], True
    if resultados:
        i = min(resultados, key=lambda k: resultados[k][0])  
        return i, resultados[i][0], resultados[i][1], False
    return None, None, None, False

# ----------------------------------------------------------------------------
# Compressão de PDF
# ----------------------------------------------------------------------------
def _estrutural(caminho_pdf, destino):
    doc = pymupdf.open(caminho_pdf)
    try:
        _salvar_otimizado(doc, destino)
    finally:
        doc.close()

def _tentar_reamostrar(caminho_pdf, destino, dpi, qualidade):
    doc = pymupdf.open(caminho_pdf)
    try:
        info = {}
        for pno, pagina in enumerate(doc):
            for item in pagina.get_images(full=True):
                xref, smask = item[0], item[1]
                larg_pol = 0.0
                try:
                    for r in pagina.get_image_rects(xref): larg_pol = max(larg_pol, r.width / 72.0)
                except Exception:
                    pass
                if xref in info: info[xref]["larg_pol"] = max(info[xref]["larg_pol"], larg_pol)
                else: info[xref] = {"pno": pno, "smask": smask, "larg_pol": larg_pol}

        for xref, d in info.items():
            if d["smask"]: continue
            try:
                extraida = doc.extract_image(xref)
                if not extraida: continue
                dados = extraida["image"]
                if len(dados) < MIN_BYTES_IMAGEM: continue

                img = Image.open(io.BytesIO(dados))
                img.load()
                if img.mode in ("1", "P", "PA") or (img.mode == "RGB" and img.getcolors(maxcolors=MAX_CORES_GRAFICO) is not None): continue  
                if img.mode not in ("RGB", "L"): img = img.convert("RGB")

                if d["larg_pol"] > 0:
                    alvo_w = max(1, int(d["larg_pol"] * dpi))
                    if img.width > alvo_w:
                        alvo_h = max(1, round(img.height * alvo_w / img.width))
                        img = img.resize((alvo_w, alvo_h), Image.LANCZOS)

                buf = io.BytesIO()
                img.save(buf, "JPEG", quality=qualidade, optimize=True)
                novo = buf.getvalue()

                if len(novo) < len(dados) * 0.9: doc[d["pno"]].replace_image(xref, stream=novo)
            except Exception:
                continue  

        _salvar_otimizado(doc, destino)
    finally:
        doc.close()

def _rasterizar(caminho_pdf, destino, dpi, qualidade):
    origem = pymupdf.open(caminho_pdf)
    saida = pymupdf.open()
    try:
        for pagina in origem:
            pix = pagina.get_pixmap(dpi=dpi)
            dados = pix.tobytes("jpeg", jpg_quality=qualidade)
            nova = saida.new_page(width=pagina.rect.width, height=pagina.rect.height)
            nova.insert_image(nova.rect, stream=dados)
        saida.save(destino, garbage=4, deflate=True)
    finally:
        origem.close()
        saida.close()

def comprimir_pdf(caminho_pdf, caminho_saida=None):
    nome = os.path.basename(caminho_pdf)
    destino_final = caminho_saida or caminho_pdf
    nome_interno = os.path.basename(destino_final)
    destino_zip = os.path.splitext(destino_final)[0] + ".zip"
    alvo = LIMITE_BYTES * MARGEM
    base = os.path.splitext(caminho_pdf)[0]
    temp_estrutural = f"{base}_estrutural.pdf"
    niveis_img = NIVEIS_PDF[: PISO_PDF + 1]
    niveis_ras = NIVEIS_RASTER[: PISO_RASTER + 1]
    todos_resultados = []

    print(f"\n[PDF] Iniciando otimização de '{nome}' ({mb(caminho_pdf):.2f} MB) | Alvo: {mb(alvo):.2f} MB")
    gui_queue.put(("ABRIR_MONITOR", nome))

    def buscar(niveis, gerar, descrever, tag, medir=_medir_arquivo, rotulo=""):
        res = {}
        todos_resultados.append(res)
        return busca_binaria(niveis, gerar, alvo, descrever, f"{base}_{tag}", ".pdf", res, medir=medir, rotulo=rotulo)

    def gerar_img(destino, n): _tentar_reamostrar(temp_estrutural, destino, n[0], n[1])
    def gerar_ras(destino, n): _rasterizar(caminho_pdf, destino, n[0], n[1])
    def desc_img(n): return f"{n[0]} DPI, Q={n[1]}"
    def desc_ras(n): return f"raster {n[0]} DPI, Q={n[1]}"

    _limpar_residuos(base)
    try:
        print("   - [FASE 0] Otimização estrutural...")
        gui_queue.put(("ATUALIZAR_FASE", "Fase 0: Otimização Estrutural"))
        gui_queue.put(("ATUALIZAR_STATUS", "Removendo metadados..."))
        
        _estrutural(caminho_pdf, temp_estrutural)
        _ocultar(temp_estrutural)
        
        tam_estrutural = os.path.getsize(temp_estrutural)
        print(f"     -> Estrutural: {mb(tam_estrutural):.2f} MB")
        if tam_estrutural <= alvo:
            _desocultar(temp_estrutural)
            os.replace(temp_estrutural, destino_final)
            print(f"   - [CONCLUÍDO] Salvo em '{os.path.basename(destino_final)}' ({mb(destino_final):.2f} MB).")
            return

        print("   - [FASE 1] Busca binária (Texto preservado)...")
        gui_queue.put(("ATUALIZAR_FASE", "Fase 1: Busca binária (Texto preservado)"))
        idx, _, cam, coube = buscar(niveis_img, gerar_img, desc_img, "busca")
        if coube:
            _desocultar(cam)
            os.replace(cam, destino_final)
            print(f"   - [CONCLUÍDO] Nível {idx} salvo em '{os.path.basename(destino_final)}' ({mb(destino_final):.2f} MB).")
            return

        if PERMITIR_RASTERIZACAO:
            print("   - [FASE 2] Busca binária por rasterização...")
            gui_queue.put(("ATUALIZAR_FASE", "Fase 2: Rasterização (Perde texto)"))
            idx, _, cam, coube = buscar(niveis_ras, gerar_ras, desc_ras, "raster")
            if coube:
                _desocultar(cam)
                os.replace(cam, destino_final)
                print(f"   - [CONCLUÍDO] Raster Nível {idx} salvo em '{os.path.basename(destino_final)}' ({mb(destino_final):.2f} MB).")
                return

        if PERMITIR_ZIP:
            print("   - [FASE 3] Compactação ZIP estrutural...")
            gui_queue.put(("ATUALIZAR_FASE", "Fase 3: Compactação Estrutural (ZIP)"))
            sem_perdas = temp_estrutural if tam_estrutural < os.path.getsize(caminho_pdf) else caminho_pdf
            tam_zip = _medir_zip(sem_perdas)
            print(f"     -> ZIP sem perdas: {mb(tam_zip):.2f} MB")
            if tam_zip <= alvo:
                _desocultar(sem_perdas)
                _zipar(sem_perdas, destino_zip, nome_interno)
                print(f"   - [CONCLUÍDO] Gerado '{os.path.basename(destino_zip)}' ({mb(destino_zip):.2f} MB).")
                return

            print("   - [FASE 3] Busca binária + ZIP...")
            gui_queue.put(("ATUALIZAR_FASE", "Fase 3: ZIP + Compressão de Imagens"))
            idx, _, cam, coube = buscar(niveis_img, gerar_img, desc_img, "busca", _medir_zip, " (zip)")
            if coube:
                _desocultar(cam)
                _zipar(cam, destino_zip, nome_interno)
                print(f"   - [CONCLUÍDO] Gerado '{os.path.basename(destino_zip)}' a partir do Nível {idx}.")
                return

            if PERMITIR_RASTERIZACAO:
                print("   - [FASE 3] Busca binária raster + ZIP...")
                gui_queue.put(("ATUALIZAR_FASE", "Fase 3: ZIP + Rasterização Extrema"))
                idx, _, cam, coube = buscar(niveis_ras, gerar_ras, desc_ras, "raster", _medir_zip, " (zip)")
                if coube:
                    _desocultar(cam)
                    _zipar(cam, destino_zip, nome_interno)
                    print(f"   - [CONCLUÍDO] Gerado '{os.path.basename(destino_zip)}' a partir do Raster Nível {idx}.")
                    return

        print("   - [MELHOR ESFORÇO] Nenhum nível isolado coube no limite; avaliando opções...")
        gui_queue.put(("FECHAR_MONITOR", ""))
        
        caminhos_ordenados = []
        if os.path.exists(temp_estrutural):
            caminhos_ordenados.append(temp_estrutural)
        for res in todos_resultados:
            for nivel in sorted(res.keys()):
                _, c = res[nivel]
                if os.path.exists(c): caminhos_ordenados.append(c)
                    
        if caminhos_ordenados:
            menor_tamanho_fisico = min(os.path.getsize(c) for c in caminhos_ordenados)
            alvo_fatia = LIMITE_BYTES * MARGEM
            min_partes = math.ceil(menor_tamanho_fisico / alvo_fatia)
            orcamento_bytes = min_partes * alvo_fatia
            
            melhor_caminho_otimizado = None
            for c in caminhos_ordenados:
                if os.path.getsize(c) <= orcamento_bytes:
                    melhor_caminho_otimizado = c
                    break
                    
            if melhor_caminho_otimizado:
                print(f"     -> Menor tamanho obtido: {mb(menor_tamanho_fisico):.2f} MB | Mínimo de partes: {min_partes}")
                print(f"     -> Candidato escolhido ({mb(melhor_caminho_otimizado):.2f} MB): {os.path.basename(melhor_caminho_otimizado)}")
                _desocultar(melhor_caminho_otimizado)
                quer_fatiar = popup_decisao_fatiar(nome, e_pdf=True)
                if quer_fatiar:
                    sucesso_fat = fatiar_pdf_dinamico(melhor_caminho_otimizado, base)
                    if not sucesso_fat:
                        destino_melhor_esforco = f"{base}_MELHOR_ESFORCO.zip"
                        _zipar(melhor_caminho_otimizado, destino_melhor_esforco, nome_interno)
                        print(f"     -> Fatiamento inviável; salvo ZIP: {os.path.basename(destino_melhor_esforco)}")
                else:
                    destino_melhor_esforco = f"{base}_MELHOR_ESFORCO.zip"
                    _zipar(melhor_caminho_otimizado, destino_melhor_esforco, nome_interno)
                    print(f"     -> Retido ZIP: {os.path.basename(destino_melhor_esforco)} ({mb(destino_melhor_esforco):.2f} MB)")
        else:
            print("   - [AVISO] Nenhum arquivo temporário disponível para Melhor Esforço.")
            
    finally:
        gui_queue.put(("FECHAR_MONITOR", ""))
        _remover(temp_estrutural)
        for res in todos_resultados:
            for _, (_, p) in res.items():
                _remover(p)

# ----------------------------------------------------------------------------
# Compressão de PPTX
# ----------------------------------------------------------------------------
def _processar_midia_pptx(nome, dados, lado_max, qualidade):
    ext = os.path.splitext(nome)[1].lower()
    if ext not in (".jpg", ".jpeg", ".png") or len(dados) < MIN_BYTES_IMAGEM: return dados
    try:
        img = Image.open(io.BytesIO(dados))
        img.load()
        if ext == ".png":
            if img.mode != "RGB" or img.getcolors(maxcolors=MAX_CORES_GRAFICO) is not None: return dados
        else:
            if img.mode not in ("RGB", "L") or img.getexif().get(274, 1) != 1: return dados

        if max(img.size) > lado_max: img.thumbnail((lado_max, lado_max), Image.LANCZOS)
        buf = io.BytesIO()
        if ext == ".png": img.save(buf, "PNG", optimize=True)
        else: img.save(buf, "JPEG", quality=qualidade, optimize=True)
        novo = buf.getvalue()
        return novo if len(novo) < len(dados) * 0.9 else dados
    except Exception:
        return dados

def _recomprimir_pptx(caminho_pptx, destino, lado_max, qualidade):
    with zipfile.ZipFile(caminho_pptx) as zin, zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            dados = zin.read(item.filename)
            if item.filename.startswith("ppt/media/"):
                dados = _processar_midia_pptx(item.filename, dados, lado_max, qualidade)
            zout.writestr(item, dados, compress_type=zipfile.ZIP_DEFLATED)

def comprimir_pptx(caminho_pptx, caminho_saida):
    nome = os.path.basename(caminho_pptx)
    alvo = LIMITE_BYTES * MARGEM
    base = os.path.splitext(caminho_saida)[0]
    destino_zip = base + ".zip"
    nome_interno = os.path.basename(caminho_saida)
    niveis = NIVEIS_PPTX[: PISO_PPTX + 1]
    todos_resultados = []
    
    print(f"\n[PPTX] Iniciando otimização de '{nome}' ({mb(caminho_pptx):.2f} MB)")
    gui_queue.put(("ABRIR_MONITOR", nome))

    def buscar(tag, medir=_medir_arquivo, rotulo=""):
        res = {}
        todos_resultados.append(res)
        return busca_binaria(
            niveis,
            lambda destino, n: _recomprimir_pptx(caminho_pptx, destino, n[0], n[1]),
            alvo,
            lambda n: f"até {n[0]}px, Q={n[1]}",
            f"{base}_{tag}",
            ".pptx",
            res,
            medir=medir,
            rotulo=rotulo,
        )

    if os.path.getsize(caminho_pptx) <= alvo:
        shutil.copy2(caminho_pptx, caminho_saida)
        print(f"   - [OK] Já dentro do limite ({mb(caminho_saida):.2f} MB). Copiado para '{os.path.basename(caminho_saida)}'.")
        gui_queue.put(("FECHAR_MONITOR", ""))
        return

    _limpar_residuos(base)
    try:
        print("   - [FASE 1] Redução direta de mídia...")
        gui_queue.put(("ATUALIZAR_FASE", "Fase 1: Redução Direta de Mídia"))
        idx, _, cam, coube = buscar("busca")
        if coube:
            _desocultar(cam)
            os.replace(cam, caminho_saida)
            print(f"   - [CONCLUÍDO] Nível {idx} salvo em '{os.path.basename(caminho_saida)}' ({mb(caminho_saida):.2f} MB).")
            return

        if PERMITIR_ZIP:
            print("   - [FASE 2] Compactação ZIP nativa...")
            gui_queue.put(("ATUALIZAR_FASE", "Fase 2: Tentando ZIP Nativo"))
            tam_zip = _medir_zip(caminho_pptx)
            print(f"     -> ZIP nativo: {mb(tam_zip):.2f} MB")
            if tam_zip <= alvo:
                _zipar(caminho_pptx, destino_zip, nome_interno)
                print(f"   - [CONCLUÍDO] Gerado '{os.path.basename(destino_zip)}' ({mb(destino_zip):.2f} MB).")
                return

            print("   - [FASE 2] Busca binária + ZIP...")
            gui_queue.put(("ATUALIZAR_FASE", "Fase 2: Tentando ZIP + Mídia Reduzida"))
            idx, _, cam, coube = buscar("busca", _medir_zip, " (zip)")
            if coube:
                _desocultar(cam)
                _zipar(cam, destino_zip, nome_interno)
                print(f"   - [CONCLUÍDO] Gerado '{os.path.basename(destino_zip)}' a partir do Nível {idx}.")
                return

        print("   - [MELHOR ESFORÇO] Nenhum nível coube no limite para PPTX.")
        gui_queue.put(("FECHAR_MONITOR", ""))
        menor_tamanho = float('inf')
        melhor_caminho_temp = None
        for res in todos_resultados:
            for _, (t, c) in res.items():
                if t < menor_tamanho:
                    menor_tamanho = t
                    melhor_caminho_temp = c
                    
        if melhor_caminho_temp:
            _desocultar(melhor_caminho_temp)
            manter = popup_decisao_fatiar(nome, e_pdf=False)
            if manter:
                destino_melhor_esforco = f"{base}_MELHOR_ESFORCO.zip"
                _zipar(melhor_caminho_temp, destino_melhor_esforco, nome_interno)
                print(f"     -> Retido ZIP: {os.path.basename(destino_melhor_esforco)} ({mb(destino_melhor_esforco):.2f} MB)")
            else:
                print("     -> Arquivo de Melhor Esforço descartado pelo usuário.")
            
    finally:
        gui_queue.put(("FECHAR_MONITOR", ""))
        for res in todos_resultados:
            for _, (_, p) in res.items():
                _remover(p)

# ----------------------------------------------------------------------------
# Conversão COM Segura
# ----------------------------------------------------------------------------
def _salvar_powerpoint_como(caminho_entrada, caminho_saida, formato):
    powerpoint = win32com.client.Dispatch("PowerPoint.Application")
    try:
        apresentacao = powerpoint.Presentations.Open(caminho_entrada, WithWindow=False)
        apresentacao.SaveAs(caminho_saida, formato)
        apresentacao.Close()
    finally:
        powerpoint.Quit()

# ----------------------------------------------------------------------------
# Processamento Base
# ----------------------------------------------------------------------------
def _listar_arquivos():
    for arquivo in sorted(os.listdir(DIRETORIO_ORIGEM)):
        caminho = os.path.join(DIRETORIO_ORIGEM, arquivo)
        if not os.path.isfile(caminho): continue
        nome, ext = os.path.splitext(arquivo)
        if nome.endswith(SUFIXO_SAIDA) or any(t in nome for t in ("_temp", "_busca", "_estrutural", "_raster", "_MELHOR_ESFORCO", "_Parte")):
            continue
        yield arquivo, caminho, nome, ext.lower()

def execucao_trabalhadora(modo):
    pythoncom.CoInitialize()
    nomes_processados = set()
    print(f"\n=== INICIANDO EXECUÇÃO (Modo {modo}) em '{DIRETORIO_ORIGEM}' ===")
    try:
        for arquivo, caminho_completo, nome, extensao in _listar_arquivos():
            if nome in nomes_processados:
                print(f"\n[IGNORADO] '{arquivo}': base '{nome}' já processada.")
                continue
            nomes_processados.add(nome)
            
            caminho_saida_pdf = os.path.join(DIRETORIO_ORIGEM, f"{nome}.pdf")
            try:
                if modo == "1":
                    if extensao == ".pdf":
                        print(f"\n[ARQUIVO] '{arquivo}' já é PDF ({mb(caminho_completo):.2f} MB).")
                    elif extensao in [".docx", ".doc"]:
                        print(f"\n[DOCX/DOC] Convertendo '{arquivo}' para PDF...")
                        convert(caminho_completo, caminho_saida_pdf)
                    elif extensao in [".ppt", ".pptx"]:
                        print(f"\n[PPT/PPTX] Convertendo '{arquivo}' para PDF...")
                        _salvar_powerpoint_como(caminho_completo, caminho_saida_pdf, 32)
                    elif extensao in [".jpg", ".jpeg", ".png"]:
                        print(f"\n[IMAGEM] Convertendo '{arquivo}' para PDF...")
                        with Image.open(caminho_completo) as img:
                            if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
                                img = img.convert("RGBA")
                                fundo = Image.new("RGB", img.size, (255, 255, 255))
                                fundo.paste(img, mask=img.getchannel("A"))
                                img = fundo
                            else: img = img.convert("RGB")
                            img.thumbnail((2480, 2480))
                            img.save(caminho_saida_pdf, "PDF", quality=85, optimize=True)
                    else:
                        continue
                        
                    if os.path.getsize(caminho_saida_pdf) > LIMITE_BYTES:
                        comprimir_pdf(caminho_saida_pdf)
                    else:
                        print(f"   - [OK] '{os.path.basename(caminho_saida_pdf)}' tem {mb(caminho_saida_pdf):.2f} MB (<= {mb(LIMITE_BYTES):.0f} MB).")
                
                elif modo == "2":
                    if extensao not in (".pdf", ".pptx", ".ppt"): continue
                    print(f"\n[COMPRIMIR] '{arquivo}' ({mb(caminho_completo):.2f} MB)")
                    if os.path.getsize(caminho_completo) <= LIMITE_BYTES:
                        print(f"   - [OK] Já tem {mb(caminho_completo):.2f} MB. Nada a fazer.")
                        continue
                    
                    if extensao == ".pdf": comprimir_pdf(caminho_completo, _caminho_saida(caminho_completo))
                    elif extensao == ".pptx": comprimir_pptx(caminho_completo, _caminho_saida(caminho_completo))
                    else:
                        temp_pptx = os.path.join(DIRETORIO_ORIGEM, f"{nome}_temp.pptx")
                        try:
                            print("   - Convertendo .ppt para .pptx temporário...")
                            _salvar_powerpoint_como(caminho_completo, temp_pptx, 24)
                            _ocultar(temp_pptx)
                            comprimir_pptx(temp_pptx, _caminho_saida(caminho_completo, ".pptx"))
                        finally:
                            _remover(temp_pptx)
            except Exception as e:
                print(f"[ERRO] Falha ao processar '{arquivo}': {e}")
    finally:
        pythoncom.CoUninitialize()
        print("\n=== EXECUÇÃO FINALIZADA ===")
        gui_queue.put(("MENSAGEM_FINAL", ""))
        gui_queue.put(("ENCERRAR_APP", ""))

# ----------------------------------------------------------------------------
# Interface Principal de Entrada
# ----------------------------------------------------------------------------
def main():
    if not os.path.exists(DIRETORIO_ORIGEM):
        os.makedirs(DIRETORIO_ORIGEM)

    root = tk.Tk()
    global app_gui
    app_gui = GUIController(root)
    
    janela_escolha = tk.Toplevel(root)
    janela_escolha.title("Gestor de Compressão de Arquivos")
    
    largura, altura = 500, 220
    x = (janela_escolha.winfo_screenwidth() // 2) - (largura // 2)
    y = (janela_escolha.winfo_screenheight() // 2) - (altura // 2)
    janela_escolha.geometry(f"{largura}x{altura}+{x}+{y}")
    janela_escolha.resizable(False, False)
    
    def iniciar(modo):
        janela_escolha.destroy()
        t = threading.Thread(target=execucao_trabalhadora, args=(modo,), daemon=True)
        t.start()
        
    tk.Label(janela_escolha, text="Gestor de Otimização", font=("Arial", 12, "bold")).pack(pady=(10,5))
    tk.Label(janela_escolha, text="Coloque os arquivos na pasta 'Padre' no seu Desktop", font=("Arial", 9)).pack(pady=(0,10))
    
    tk.Button(janela_escolha, text="[1] Converter para PDF e Aplicar Compressão (20MB)", font=("Arial", 10), bg="#e0e0e0", command=lambda: iniciar("1"), width=45).pack(pady=5)
    tk.Button(janela_escolha, text="[2] Apenas Comprimir (Mantém extensões originais)", font=("Arial", 10), bg="#e0e0e0", command=lambda: iniciar("2"), width=45).pack(pady=5)
    
    def on_close():
        root.quit()
        
    janela_escolha.protocol("WM_DELETE_WINDOW", on_close)
    root.mainloop()

if __name__ == "__main__":
    main()