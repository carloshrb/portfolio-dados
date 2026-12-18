"""Testes da leitura por IA sem chamar a API (a chamada é simulada). Rodar com: pytest"""
import base64
import io

from PIL import Image

import ia_mecanica as ia


def imagem_png(lado=3000):
    buf = io.BytesIO()
    Image.new("RGB", (lado, lado // 2), "red").save(buf, "PNG")
    return buf.getvalue()


def test_imagem_e_reduzida_antes_de_ir_para_a_api():
    b64 = ia.preparar_imagem(imagem_png(3000))
    img = Image.open(io.BytesIO(base64.b64decode(b64)))
    assert max(img.size) <= 1600 and img.format == "JPEG"


def test_resposta_com_crases_e_fracao_e_normalizada():
    texto = '```json\n{"base_faixas": "percentual_meta", "faixas": [{"minimo": 1.0, "premio": "R$ 250,00"},' \
            ' {"minimo": 0.8, "premio": 100}], "confianca": "alta"}\n```'
    r = ia.normalizar(ia.extrair_json(texto))
    assert r["faixas"] == [{"minimo_pct": 80.0, "premio": 100.0}, {"minimo_pct": 100.0, "premio": 250.0}]


def test_valor_desconhecido_vira_padrao_seguro():
    r = ia.normalizar({"base_faixas": "qualquer", "confianca": "certeza"})
    assert r["base_faixas"] == "nenhuma" and r["confianca"] == "baixa"


def test_mesma_arte_so_chama_a_ia_uma_vez(tmp_path, monkeypatch):
    monkeypatch.setattr(ia, "PASTA_CACHE", tmp_path)
    monkeypatch.setattr(ia, "ARQUIVO_CACHE", tmp_path / "cache.json")
    monkeypatch.setenv("GEMINI_API_KEY", "teste")
    monkeypatch.setenv("GEMINI_MODEL", "modelo-teste")
    chamadas = []

    def falso(imagem_b64, api_key, modelo):
        chamadas.append(1)
        return '{"base_faixas": "percentual_meta", "faixas": [{"minimo": 100, "premio": 200}]}', {"total": 10}

    monkeypatch.setattr(ia, "chamar_gemini", falso)
    arte = imagem_png(800)
    primeira = ia.ler_mecanica(arte)
    segunda = ia.ler_mecanica(arte)
    assert len(chamadas) == 1
    assert primeira["origem"] == "ia" and segunda["origem"] == "cache"
