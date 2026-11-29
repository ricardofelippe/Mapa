"""Gera o catálogo alfabético de objetos a partir da base de consulta do PNCP.

Entrada local: dados/atas_classificacao.json
Saída local: dados/catalogo_objetos.json

As descrições originais são preservadas. Objetos só são agrupados quando
o texto original de objetoContratacao é exatamente igual.
"""
from __future__ import annotations

import json
import os
import re
import sys
import tempfile
import unicodedata
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any

PASTA_PROJETO = Path(__file__).resolve().parents[1]
PASTA_DADOS = PASTA_PROJETO / "dados"
ARQUIVO_ENTRADA = PASTA_DADOS / "atas_classificacao.json"
ARQUIVO_SAIDA = PASTA_DADOS / "catalogo_objetos.json"


def carregar_base(caminho: Path) -> list[dict[str, Any]]:
    if not caminho.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")

    documento = json.loads(caminho.read_text(encoding="utf-8"))
    if not isinstance(documento, dict):
        raise ValueError("A base de consulta não contém um objeto JSON válido.")

    registros = documento.get("registros")
    if not isinstance(registros, list):
        raise ValueError("A base não contém uma lista válida em 'registros'.")
    if not all(isinstance(item, dict) for item in registros):
        raise ValueError("Há registro em formato inválido na base de consulta.")
    return registros


def normalizar_chave(texto: str) -> str:
    """Gera chave de pesquisa sem acentos, em minúsculas e com espaços uniformes."""
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    texto = texto.casefold()
    texto = re.sub(r"[^a-z0-9]+", " ", texto)
    return " ".join(texto.split())


def salvar_atomico(caminho: Path, documento: dict[str, Any]) -> None:
    caminho.parent.mkdir(parents=True, exist_ok=True)
    conteudo = json.dumps(documento, ensure_ascii=False, indent=2) + "\n"

    fd, nome_temp = tempfile.mkstemp(
        prefix=f".{caminho.stem}_", suffix=".tmp", dir=caminho.parent
    )
    temporario = Path(nome_temp)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as arquivo:
            arquivo.write(conteudo)
            arquivo.flush()
            os.fsync(arquivo.fileno())
        os.replace(temporario, caminho)
    finally:
        temporario.unlink(missing_ok=True)


def gerar_catalogo() -> dict[str, Any]:
    print("GERAÇÃO DO CATÁLOGO DE OBJETOS — PNCP")
    print("--------------------------------------")

    registros = carregar_base(ARQUIVO_ENTRADA)
    contagem: Counter[str] = Counter()
    sem_objeto = 0

    for indice, registro in enumerate(registros, start=1):
        objeto = registro.get("objetoContratacao")
        if not isinstance(objeto, str) or not objeto.strip():
            sem_objeto += 1
            continue
        # A chave é o texto original exato: não funde descrições semelhantes.
        contagem[objeto] += 1

    itens = [
        {
            "objetoContratacao": descricao,
            "objetoContratacaoChave": normalizar_chave(descricao),
            "quantidadeAtas": quantidade,
        }
        for descricao, quantidade in contagem.items()
    ]
    itens.sort(
        key=lambda item: (
            item["objetoContratacaoChave"],
            item["objetoContratacao"].casefold(),
        )
    )

    saida = {
        "metadados": {
            "versao": 1,
            "geradoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "fonte": ARQUIVO_ENTRADA.name,
            "quantidadeAtasAnalisadas": len(registros),
            "quantidadeObjetosDistintos": len(itens),
            "quantidadeRegistrosSemObjeto": sem_objeto,
            "regraDistincao": (
                "Descrições agrupadas somente quando objetoContratacao "
                "é exatamente igual ao texto original."
            ),
            "ordenacao": "objetoContratacaoChave em ordem alfabética",
        },
        "objetos": itens,
    }

    salvar_atomico(ARQUIVO_SAIDA, saida)
    print(f"Atas analisadas: {len(registros):,}")
    print(f"Objetos distintos: {len(itens):,}")
    print(f"Registros sem objeto: {sem_objeto:,}")
    print(f"Arquivo gerado: {ARQUIVO_SAIDA}")
    print("\nCATÁLOGO GERADO COM SUCESSO.")
    return saida


def main() -> int:
    try:
        gerar_catalogo()
        return 0
    except (OSError, ValueError, json.JSONDecodeError) as erro:
        print(f"\nERRO: {type(erro).__name__}: {erro}", file=sys.stderr)
        print("O catálogo anterior, se existente, não foi substituído.", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
