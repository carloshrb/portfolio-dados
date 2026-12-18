"""
Leitura da mecânica da campanha com IA (Gemini), para parametrizar a campanha sem digitar as regras.

Cada campanha vem com uma "arte" (imagem do regulamento). Este módulo manda a imagem para o Gemini e recebe de
volta um JSON com as faixas de premiação, o critério e o período. O painel mostra o resultado como SUGESTÃO:
quem confirma é a pessoa, e só então as faixas passam a valer.

Como o uso de tokens fica baixo (dá para rodar na cota gratuita do Gemini):
  1. Uma chamada por arte: o resultado fica em cache, com a chave = hash da imagem + versão do prompt.
     Abrir a mesma campanha de novo não chama a IA.
  2. A imagem é reduzida (no máximo 1600 px no maior lado, JPEG 85) antes de ir para a API.
  3. A resposta é um JSON curto, com campos e tamanhos definidos no prompt, e limite de tokens de saída.
  4. Modelo "flash-lite", o mais leve da família, e temperatura baixa (respostas estáveis).
  5. A IA só lê a regra. Os insights e os números do painel são calculados com pandas, sem IA.

A chave fica na variável de ambiente GEMINI_API_KEY, nunca no código.
"""
from __future__ import annotations

import base64
import hashlib
import io
import json
import os
import re
from datetime import datetime
from pathlib import Path

import requests
from PIL import Image

VERSAO_PROMPT = "mecanica-v1"
PASTA_CACHE = Path(__file__).parent / ".cache_ia"
ARQUIVO_CACHE = PASTA_CACHE / "mecanicas.json"
API = "https://generativelanguage.googleapis.com/v1beta"

PROMPT = """Você está lendo a arte de uma campanha comercial de incentivo para vendedores de uma distribuidora.
Responda APENAS com um JSON válido, sem texto fora dele, neste formato:
{
  "resumo": "como a campanha funciona, em até 300 caracteres",
  "metrica_principal": "o que é medido (ex.: caixas vendidas da linha X)",
  "base_faixas": "percentual_meta" | "quantidade" | "nenhuma",
  "faixas": [{"minimo": 80, "premio": 100.0}],
  "premio_por": "vendedor" | "equipe" | "desconhecido",
  "criterios": ["condições obrigatórias para ganhar"],
  "periodo": "período como escrito na arte",
  "confianca": "alta" | "media" | "baixa"
}
Regras:
- Use SOMENTE o que está escrito na imagem. Não invente valores.
- Se algo não estiver claro, use null ou lista vazia e marque "confianca": "baixa".
- "percentual_meta": faixas por % da meta (80 = 80%). Valores em R$ como número (R$ 50,00 -> 50.0).
- Ordene as faixas do menor para o maior mínimo."""


# ---------------------------------------------------------------------------
# Preparação e cache
# ---------------------------------------------------------------------------
def preparar_imagem(imagem: bytes, max_lado: int = 1600) -> str:
    """Reduz e converte para JPEG. Retorna em base64, que é o formato que a API recebe."""
    img = Image.open(io.BytesIO(imagem))
    img = img.convert("RGB") if img.mode not in ("RGB", "L") else img
    img.thumbnail((max_lado, max_lado))
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=85)
    return base64.b64encode(buf.getvalue()).decode("ascii")


def chave_cache(imagem: bytes) -> str:
    return hashlib.sha256(VERSAO_PROMPT.encode() + imagem).hexdigest()[:24]


def ler_cache() -> dict:
    try:
        return json.loads(ARQUIVO_CACHE.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def gravar_cache(chave: str, item: dict):
    PASTA_CACHE.mkdir(exist_ok=True)
    cache = ler_cache()
    cache[chave] = item
    ARQUIVO_CACHE.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")


# ---------------------------------------------------------------------------
# Validação da resposta (a IA pode errar o formato: nada entra sem passar por aqui)
# ---------------------------------------------------------------------------
def extrair_json(texto: str) -> dict:
    t = re.sub(r"^```(?:json)?\s*|\s*```$", "", str(texto or "").strip(), flags=re.IGNORECASE)
    ini, fim = t.find("{"), t.rfind("}")
    if ini < 0 or fim <= ini:
        raise ValueError("a IA não devolveu JSON")
    return json.loads(t[ini:fim + 1])


def _numero(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("R$", "").replace("%", "").strip()
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def normalizar(bruto: dict) -> dict:
    base = str(bruto.get("base_faixas") or "nenhuma").lower()
    base = base if base in ("percentual_meta", "quantidade", "nenhuma") else "nenhuma"
    faixas = []
    for f in bruto.get("faixas") or []:
        if isinstance(f, dict) and _numero(f.get("minimo")) is not None:
            faixas.append({"minimo_pct": _numero(f["minimo"]), "premio": _numero(f.get("premio")) or 0.0})
    faixas.sort(key=lambda x: x["minimo_pct"])
    # Algumas respostas vêm em fração (0.8 em vez de 80)
    if base == "percentual_meta" and faixas and max(f["minimo_pct"] for f in faixas) <= 1.5:
        for f in faixas:
            f["minimo_pct"] *= 100
    conf = str(bruto.get("confianca") or "baixa").lower()
    return {
        "resumo": str(bruto.get("resumo") or "")[:300],
        "metrica_principal": str(bruto.get("metrica_principal") or "")[:200],
        "base_faixas": base,
        "faixas": faixas,
        "premio_por": str(bruto.get("premio_por") or "desconhecido")[:20],
        "criterios": [str(c)[:150] for c in (bruto.get("criterios") or []) if str(c).strip()][:6],
        "periodo": str(bruto.get("periodo") or "")[:80],
        "confianca": conf if conf in ("alta", "media", "baixa") else "baixa",
    }


# ---------------------------------------------------------------------------
# Chamada ao Gemini (API REST, sem SDK)
# ---------------------------------------------------------------------------
def escolher_modelo(api_key: str) -> str:
    """Usa GEMINI_MODEL se definido; senão, o primeiro modelo 'flash-lite' disponível para a chave."""
    if os.environ.get("GEMINI_MODEL"):
        return os.environ["GEMINI_MODEL"]
    r = requests.get(f"{API}/models", headers={"x-goog-api-key": api_key}, timeout=15)
    r.raise_for_status()
    modelos = [m["name"].split("/")[-1] for m in r.json().get("models", [])
               if "generateContent" in m.get("supportedGenerationMethods", [])]
    leves = sorted((m for m in modelos if "flash-lite" in m and "preview" not in m), reverse=True)
    if not leves:
        raise RuntimeError("Nenhum modelo flash-lite disponível. Defina GEMINI_MODEL.")
    return leves[0]


def chamar_gemini(imagem_b64: str, api_key: str, modelo: str) -> tuple[str, dict]:
    corpo = {
        "contents": [{"parts": [{"text": PROMPT},
                                {"inline_data": {"mime_type": "image/jpeg", "data": imagem_b64}}]}],
        "generationConfig": {"temperature": 0.2, "maxOutputTokens": 1024, "responseMimeType": "application/json"},
    }
    r = requests.post(f"{API}/models/{modelo}:generateContent", json=corpo, timeout=60,
                      headers={"Content-Type": "application/json", "x-goog-api-key": api_key})
    if not r.ok:
        raise RuntimeError(f"Gemini HTTP {r.status_code}: {r.text[:200]}")
    dados = r.json()
    partes = ((dados.get("candidates") or [{}])[0].get("content") or {}).get("parts") or []
    texto = "".join(p.get("text", "") for p in partes if not p.get("thought"))
    uso = dados.get("usageMetadata") or {}
    return texto, {"modelo": modelo, "entrada": uso.get("promptTokenCount"),
                   "saida": uso.get("candidatesTokenCount"), "total": uso.get("totalTokenCount")}


def ler_mecanica(imagem: bytes, forcar: bool = False) -> dict:
    """
    Retorna {"regras": ..., "uso": ..., "origem": "cache" | "ia", "data": ...}.
    Só chama a IA se a arte for nova (ou se forcar=True).
    """
    chave = chave_cache(imagem)
    if not forcar:
        item = ler_cache().get(chave)
        if item:
            return {**item, "origem": "cache"}
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        raise RuntimeError("Defina a variável de ambiente GEMINI_API_KEY para usar a leitura por IA.")
    modelo = escolher_modelo(api_key)
    texto, uso = chamar_gemini(preparar_imagem(imagem), api_key, modelo)
    regras = normalizar(extrair_json(texto))
    item = {"regras": regras, "uso": uso, "data": datetime.now().isoformat(timespec="minutes")}
    gravar_cache(chave, item)
    return {**item, "origem": "ia"}


def ia_disponivel() -> bool:
    return bool(os.environ.get("GEMINI_API_KEY", "").strip())
