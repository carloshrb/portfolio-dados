"""
Configurações das campanhas, salvas em um JSON local (.config/campanhas.json).

O arquivo de cada campanha traz os valores padrão. O que a equipe ajusta na tela ⚙️ (gerências participantes,
vigência, unidade, cor, faixas de premiação e dias sem expediente) fica salvo aqui e tem prioridade.
Assim ninguém precisa editar planilha ou código para corrigir uma regra.
"""
from __future__ import annotations

import json
from datetime import date
from pathlib import Path

ARQUIVO = Path(__file__).parent / ".config" / "campanhas.json"


def carregar() -> dict:
    try:
        dados = json.loads(ARQUIVO.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError):
        dados = {}
    dados.setdefault("campanhas", {})
    dados.setdefault("dias_sem_expediente", [])
    return dados


def salvar(dados: dict):
    ARQUIVO.parent.mkdir(exist_ok=True)
    ARQUIVO.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")


def da_campanha(nome: str) -> dict:
    return carregar()["campanhas"].get(nome, {})


def salvar_campanha(nome: str, valores: dict):
    dados = carregar()
    dados["campanhas"][nome] = {**dados["campanhas"].get(nome, {}), **valores}
    salvar(dados)


def restaurar_campanha(nome: str):
    dados = carregar()
    dados["campanhas"].pop(nome, None)
    salvar(dados)


def dias_sem_expediente() -> set[date]:
    return {date.fromisoformat(d["data"]) for d in carregar()["dias_sem_expediente"] if d.get("data")}


def salvar_dias_sem_expediente(lista: list[dict]):
    dados = carregar()
    dados["dias_sem_expediente"] = sorted(lista, key=lambda d: d["data"])
    salvar(dados)
