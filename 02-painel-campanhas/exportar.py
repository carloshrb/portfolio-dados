"""
Exportação da apresentação das campanhas em PDF e PowerPoint.

Origem da funcionalidade: montar à mão a apresentação de cada gerência, juntando várias campanhas de planilhas
diferentes, tomava muito tempo. Aqui ela sai em poucos cliques: uma capa e um slide (ou página) por campanha,
cada um na cor da marca, com indicadores, insights e a tabela dos vendedores daquela gerência.

Entrada: uma lista de "seções", uma por campanha, montada pelo painel:
    {"nome", "cor", "subtitulo", "kpis": [(rótulo, valor)], "insights": [str], "tabela": DataFrame já formatado}
"""
from __future__ import annotations

import io
from datetime import datetime

import pandas as pd
from fpdf import FPDF
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

LINHAS_POR_SLIDE = 14


def hex_rgb(h: str) -> tuple[int, int, int]:
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def cor_texto(h: str) -> tuple[int, int, int]:
    r, g, b = hex_rgb(h)
    return (30, 41, 59) if (0.299 * r + 0.587 * g + 0.114 * b) > 160 else (255, 255, 255)


def latin1(texto) -> str:
    """As fontes padrão do PDF só têm Latin-1: troca emojis e símbolos que não existem nela."""
    trocas = {"—": "-", "–": "-", "→": "->", "✅": "", "🟢": "", "🟡": "", "🔴": "", "✓": "", "·": "-"}
    s = str(texto)
    for a, b in trocas.items():
        s = s.replace(a, b)
    return s.encode("latin-1", "ignore").decode("latin-1").strip()


def fatiar(df: pd.DataFrame, n: int) -> list[pd.DataFrame]:
    """Divide a tabela em partes de n linhas, mantendo a linha TOTAL só no fim."""
    return [df.iloc[i:i + n] for i in range(0, len(df), n)] or [df]


# ---------------------------------------------------------------------------
# PDF
# ---------------------------------------------------------------------------
def gerar_pdf(secoes: list[dict], titulo: str) -> bytes:
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.set_margins(12, 12, 12)
    largura = pdf.w - 24

    # Capa
    pdf.add_page()
    pdf.set_fill_color(30, 41, 59)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 22)
    pdf.cell(largura, 18, latin1(titulo), align="C", fill=True, new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 11)
    pdf.cell(largura, 9, latin1(f"Gerado em {datetime.now():%d/%m/%Y %H:%M}"), align="C", fill=True,
             new_x="LMARGIN", new_y="NEXT")
    pdf.ln(10)
    pdf.set_text_color(30, 41, 59)
    pdf.set_font("Helvetica", "B", 13)
    pdf.cell(largura, 8, latin1(f"Campanhas neste caderno ({len(secoes)}):"), new_x="LMARGIN", new_y="NEXT")
    for s in secoes:
        y = pdf.get_y() + 2
        pdf.set_fill_color(*hex_rgb(s["cor"]))
        pdf.rect(12, y, 3, 8, style="F")
        pdf.set_xy(18, y)
        pdf.set_font("Helvetica", "", 12)
        pdf.cell(largura - 6, 8, latin1(f"{s['nome']}  -  {s['subtitulo']}"), new_x="LMARGIN", new_y="NEXT")

    for s in secoes:
        for parte_idx, parte in enumerate(fatiar(s["tabela"], 22)):
            pdf.add_page()
            pdf.set_fill_color(*hex_rgb(s["cor"]))
            pdf.set_text_color(*cor_texto(s["cor"]))
            pdf.set_font("Helvetica", "B", 16)
            sufixo = f" (continuação)" if parte_idx else ""
            pdf.cell(largura, 12, latin1(s["nome"] + sufixo), align="C", fill=True, new_x="LMARGIN", new_y="NEXT")
            pdf.set_font("Helvetica", "", 10)
            pdf.cell(largura, 7, latin1(s["subtitulo"]), align="C", fill=True, new_x="LMARGIN", new_y="NEXT")
            pdf.ln(3)
            pdf.set_text_color(30, 41, 59)
            if parte_idx == 0:
                larg_kpi = largura / max(len(s["kpis"]), 1)
                pdf.set_font("Helvetica", "", 8)
                for rot, _ in s["kpis"]:
                    pdf.cell(larg_kpi, 5, latin1(rot.upper()), align="C")
                pdf.ln(5)
                pdf.set_font("Helvetica", "B", 13)
                for _, val in s["kpis"]:
                    pdf.cell(larg_kpi, 8, latin1(val), align="C")
                pdf.ln(10)
                pdf.set_font("Helvetica", "", 9)
                for linha in s["insights"][:4]:
                    pdf.multi_cell(largura, 5, latin1("- " + linha), new_x="LMARGIN", new_y="NEXT")
                pdf.ln(2)
            pdf.set_font("Helvetica", "", 8)
            pdf.set_fill_color(248, 250, 252)
            cab = tuple(latin1(c) for c in parte.columns)
            with pdf.table(headings_style=_estilo_cab(s["cor"]), line_height=5.2, text_align="CENTER",
                           cell_fill_color=(248, 250, 252), cell_fill_mode="ROWS") as tabela:
                tabela.row(cab)
                for _, row in parte.iterrows():
                    tabela.row(tuple(latin1(v) for v in row.values))
    return bytes(pdf.output())


def _estilo_cab(cor):
    from fpdf.fonts import FontFace
    return FontFace(emphasis="BOLD", color=cor_texto(cor), fill_color=hex_rgb(cor))


# ---------------------------------------------------------------------------
# PowerPoint
# ---------------------------------------------------------------------------
def _texto(slide, x, y, w, h, texto, tamanho=12, negrito=False, cor=(30, 41, 59), alinhar=PP_ALIGN.LEFT):
    caixa = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = caixa.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = alinhar
    run = p.add_run()
    run.text = str(texto)
    run.font.size, run.font.bold, run.font.name = Pt(tamanho), negrito, "Arial"
    run.font.color.rgb = RGBColor(*cor)
    return tf


def _faixa(slide, cor, titulo, subtitulo):
    banner = slide.shapes.add_shape(1, Inches(0.35), Inches(0.25), Inches(12.63), Inches(0.85))
    banner.fill.solid()
    banner.fill.fore_color.rgb = RGBColor(*hex_rgb(cor))
    banner.line.fill.background()
    tf = banner.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for i, (txt, tam, neg) in enumerate([(titulo, 20, True), (subtitulo, 11, False)]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = txt
        r.font.size, r.font.bold, r.font.name = Pt(tam), neg, "Arial"
        r.font.color.rgb = RGBColor(*cor_texto(cor))


def _celula(cel, texto, fundo, cor, negrito=False, tamanho=10):
    """Preenche uma célula de tabela (funciona também com texto vazio)."""
    cel.fill.solid()
    cel.fill.fore_color.rgb = RGBColor(*fundo)
    par = cel.text_frame.paragraphs[0]
    par.alignment = PP_ALIGN.CENTER
    run = par.add_run()
    run.text = str(texto)
    run.font.size, run.font.bold, run.font.name = Pt(tamanho), negrito, "Arial"
    run.font.color.rgb = RGBColor(*cor)


def gerar_pptx(secoes: list[dict], titulo: str) -> bytes:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    branco = prs.slide_layouts[6]

    capa = prs.slides.add_slide(branco)
    _faixa(capa, "#1E293B", titulo, f"Gerado em {datetime.now():%d/%m/%Y %H:%M}")
    _texto(capa, 0.6, 1.5, 12, 0.5, f"Campanhas nesta apresentação ({len(secoes)}):", 16, True)
    for i, s in enumerate(secoes):
        y = 2.1 + i * 0.55
        marca = capa.shapes.add_shape(1, Inches(0.6), Inches(y + 0.05), Inches(0.12), Inches(0.38))
        marca.fill.solid()
        marca.fill.fore_color.rgb = RGBColor(*hex_rgb(s["cor"]))
        marca.line.fill.background()
        _texto(capa, 0.85, y, 11.5, 0.45, f"{s['nome']}  ·  {s['subtitulo']}", 14)

    for s in secoes:
        for parte_idx, parte in enumerate(fatiar(s["tabela"], LINHAS_POR_SLIDE)):
            slide = prs.slides.add_slide(branco)
            _faixa(slide, s["cor"], s["nome"] + (" (continuação)" if parte_idx else ""), s["subtitulo"])
            topo = 1.3
            if parte_idx == 0:
                w = 12.63 / max(len(s["kpis"]), 1)
                for i, (rot, val) in enumerate(s["kpis"]):
                    _texto(slide, 0.35 + i * w, topo, w, 0.3, rot.upper(), 9, cor=(100, 116, 139), alinhar=PP_ALIGN.CENTER)
                    _texto(slide, 0.35 + i * w, topo + 0.25, w, 0.45, val, 18, True, alinhar=PP_ALIGN.CENTER)
                tf = _texto(slide, 0.5, topo + 0.85, 12.3, 0.9, "", 11)
                for j, linha in enumerate(s["insights"][:3]):
                    p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
                    r = p.add_run()
                    r.text = "• " + linha
                    r.font.size, r.font.name = Pt(11), "Arial"
                topo += 1.95
            linhas, colunas = len(parte) + 1, len(parte.columns)
            forma = slide.shapes.add_table(linhas, colunas, Inches(0.35), Inches(topo), Inches(12.63),
                                           Inches(0.3 * linhas))
            tabela = forma.table
            for c, nome in enumerate(parte.columns):
                _celula(tabela.cell(0, c), nome, hex_rgb(s["cor"]), cor_texto(s["cor"]), negrito=True)
            for li, (_, row) in enumerate(parte.iterrows(), start=1):
                total = str(row.iloc[0]).upper() == "TOTAL"
                fundo = hex_rgb(s["cor"]) if total else ((248, 250, 252) if li % 2 else (255, 255, 255))
                cor = cor_texto(s["cor"]) if total else (30, 41, 59)
                for c, v in enumerate(row.values):
                    _celula(tabela.cell(li, c), v, fundo, cor, negrito=total)
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
