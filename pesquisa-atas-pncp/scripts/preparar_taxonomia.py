"""Valida a taxonomia e prepara arquivos operacionais locais sem sobrescrever dados.

Uso, na pasta pesquisa-atas-pncp:
    python scripts/preparar_taxonomia.py

O script não classifica atas. Apenas valida configuracao/taxonomia.json e cria
arquivos-base vazios em dados/ caso ainda não existam.
"""
from __future__ import annotations

import json
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

PROJETO = Path(__file__).resolve().parents[1]
ARQUIVO_TAXONOMIA = PROJETO / "configuracao" / "taxonomia.json"
PASTA_DADOS = PROJETO / "dados"

ARQUIVOS_OPERACIONAIS: dict[str, dict[str, Any]] = {
    "classificacoes_atas.json": {
        "metadados": {
            "versao": 1,
            "criadoEm": None,
            "descricao": "Vínculos de classificação das atas. Inicia vazio; não contém classificação automática.",
        },
        "vinculos": [],
    },
    "pendencias_classificacao.json": {
        "metadados": {
            "versao": 1,
            "criadoEm": None,
            "descricao": "Descrições que aguardam identificação ou revisão.",
        },
        "pendencias": [],
    },
}


def carregar_json(caminho: Path) -> dict[str, Any]:
    if not caminho.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")
    try:
        dados = json.loads(caminho.read_text(encoding="utf-8"))
    except json.JSONDecodeError as erro:
        raise ValueError(
            f"JSON inválido em {caminho.name}, linha {erro.lineno}, coluna {erro.colno}: {erro.msg}"
        ) from erro
    if not isinstance(dados, dict):
        raise ValueError(f"{caminho.name}: a raiz deve ser um objeto JSON.")
    return dados


def validar_taxonomia(dados: dict[str, Any]) -> list[str]:
    erros: list[str] = []
    familias = dados.get("familias")
    classificacoes = dados.get("classificacoes")
    regras = dados.get("regras")

    if not isinstance(familias, list):
        return ["'familias' deve ser uma lista."]
    if not isinstance(classificacoes, list):
        erros.append("'classificacoes' deve ser uma lista.")
        classificacoes = []
    if not isinstance(regras, dict):
        erros.append("'regras' deve ser um objeto.")
        regras = {}

    ids_familias: set[str] = set()
    nomes_familias: set[str] = set()
    for i, familia in enumerate(familias, start=1):
        if not isinstance(familia, dict):
            erros.append(f"Família na posição {i} não é um objeto.")
            continue
        fid = familia.get("id")
        nome = familia.get("nome")
        if not isinstance(fid, str) or not fid.strip():
            erros.append(f"Família na posição {i}: ID ausente ou inválido.")
        elif fid in ids_familias:
            erros.append(f"ID de família duplicado: {fid}.")
        else:
            ids_familias.add(fid)
        if not isinstance(nome, str) or not nome.strip():
            erros.append(f"Família {fid or i}: nome ausente ou inválido.")
        elif nome.casefold() in nomes_familias:
            erros.append(f"Nome de família duplicado: {nome}.")
        else:
            nomes_familias.add(nome.casefold())
        if familia.get("status") not in {"proposta", "ativa", "inativa"}:
            erros.append(f"Família {fid or i}: status inválido.")

    ids_classificacoes: set[str] = set()
    for i, classificacao in enumerate(classificacoes, start=1):
        if not isinstance(classificacao, dict):
            erros.append(f"Classificação na posição {i} não é um objeto.")
            continue
        cid = classificacao.get("id")
        nome = classificacao.get("nome")
        familia_id = classificacao.get("familiaId")
        if not isinstance(cid, str) or not cid.strip():
            erros.append(f"Classificação na posição {i}: ID ausente ou inválido.")
        elif cid in ids_classificacoes:
            erros.append(f"ID de classificação duplicado: {cid}.")
        else:
            ids_classificacoes.add(cid)
        if not isinstance(nome, str) or not nome.strip():
            erros.append(f"Classificação {cid or i}: nome ausente ou inválido.")
        if familia_id not in ids_familias:
            erros.append(
                f"Classificação {cid or i}: familiaId '{familia_id}' não existe."
            )
        if classificacao.get("status") not in {"proposta", "ativa", "inativa"}:
            erros.append(f"Classificação {cid or i}: status inválido.")

    if regras.get("familiaUnicaPorClassificacao") is not True:
        erros.append("A regra familiaUnicaPorClassificacao deve ser true.")
    if regras.get("preservarDescricaoOriginal") is not True:
        erros.append("A regra preservarDescricaoOriginal deve ser true.")
    if regras.get("sugestoesIAExigemValidacao") is not True:
        erros.append("A regra sugestoesIAExigemValidacao deve ser true.")

    return erros


def criar_se_ausente(nome: str, modelo: dict[str, Any]) -> str:
    destino = PASTA_DADOS / nome
    if destino.exists():
        return "preservado (já existia)"
    documento = json.loads(json.dumps(modelo))
    documento["metadados"]["criadoEm"] = datetime.now().astimezone().isoformat(
        timespec="seconds"
    )
    PASTA_DADOS.mkdir(parents=True, exist_ok=True)
    temporario = destino.with_suffix(".tmp")
    temporario.write_text(
        json.dumps(documento, ensure_ascii=False, indent=2) + "\\n",
        encoding="utf-8",
    )
    temporario.replace(destino)
    return "criado"


def main() -> int:
    print("PREPARAÇÃO DA TAXONOMIA — PNCP")
    print("--------------------------------")
    taxonomia = carregar_json(ARQUIVO_TAXONOMIA)
    erros = validar_taxonomia(taxonomia)
    if erros:
        print("Foram encontrados problemas:")
        for erro in erros:
            print(f"- {erro}")
        print("\\nNenhum arquivo operacional foi criado ou alterado.")
        return 1

    print(f"Famílias encontradas: {len(taxonomia['familias'])}")
    print(f"Classificações cadastradas: {len(taxonomia['classificacoes'])}")
    print("Validação estrutural: OK")
    print("\\nArquivos operacionais:")
    for nome, modelo in ARQUIVOS_OPERACIONAIS.items():
        print(f"- {nome}: {criar_se_ausente(nome, modelo)}")
    print("\\nNenhuma ata foi classificada. Nenhum arquivo existente foi sobrescrito.")
    print("PREPARAÇÃO CONCLUÍDA.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError) as erro:
        print(f"ERRO: {type(erro).__name__}: {erro}", file=sys.stderr)
        raise SystemExit(1)
