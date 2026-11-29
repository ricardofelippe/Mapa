"""Exporta planilhas para revisão humana da taxonomia dos objetos PNCP.

Entradas:
  dados/diagnostico_objetos.json
  dados/termos_objetos.json

Saídas:
  dados/revisao_objetos.csv
  dados/frequencia_termos.csv

Não altera a base de atas nem atribui categorias automaticamente.
"""
from __future__ import annotations

import csv
import json
import sys
from pathlib import Path
from typing import Any

PASTA_DADOS = Path(__file__).resolve().parents[1] / "dados"
ENTRADA_OBJETOS = PASTA_DADOS / "diagnostico_objetos.json"
ENTRADA_TERMOS = PASTA_DADOS / "termos_objetos.json"
SAIDA_OBJETOS = PASTA_DADOS / "revisao_objetos.csv"
SAIDA_TERMOS = PASTA_DADOS / "frequencia_termos.csv"


def carregar(caminho: Path, chave: str) -> list[dict[str, Any]]:
    if not caminho.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")
    documento = json.loads(caminho.read_text(encoding="utf-8"))
    if not isinstance(documento, dict) or not isinstance(documento.get(chave), list):
        raise ValueError(f"Estrutura inválida em {caminho}: esperada lista '{chave}'.")
    return documento[chave]


def main() -> int:
    objetos = carregar(ENTRADA_OBJETOS, "descricoes")
    termos = carregar(ENTRADA_TERMOS, "termos")

    with SAIDA_OBJETOS.open("w", encoding="utf-8-sig", newline="") as arquivo:
        campos = [
            "id", "quantidadeAtas", "descricaoOriginal",
            "objetoGenerico_sugerido", "classificacaoEspecifica_sugerida",
            "caracteristicas_sugeridas", "observacoes_revisor",
        ]
        escritor = csv.DictWriter(arquivo, fieldnames=campos, delimiter=";")
        escritor.writeheader()
        for item in sorted(
            objetos,
            key=lambda x: (-int(x.get("quantidadeAtas", 0)), x.get("descricaoNormalizada", "")),
        ):
            escritor.writerow({
                "id": item.get("id", ""),
                "quantidadeAtas": item.get("quantidadeAtas", 0),
                "descricaoOriginal": item.get("descricaoOriginal", ""),
                "objetoGenerico_sugerido": "",
                "classificacaoEspecifica_sugerida": "",
                "caracteristicas_sugeridas": "",
                "observacoes_revisor": "",
            })

    with SAIDA_TERMOS.open("w", encoding="utf-8-sig", newline="") as arquivo:
        campos = ["termo", "frequenciaDescricoes"]
        escritor = csv.DictWriter(arquivo, fieldnames=campos, delimiter=";")
        escritor.writeheader()
        for item in termos:
            escritor.writerow({
                "termo": item.get("termo", ""),
                "frequenciaDescricoes": item.get("frequenciaDescricoes", 0),
            })

    print("PLANILHAS DE REVISÃO GERADAS")
    print("----------------------------")
    print(f"Descrições exportadas: {len(objetos):,}")
    print(f"Termos exportados: {len(termos):,}")
    print(f"Arquivo: {SAIDA_OBJETOS}")
    print(f"Arquivo: {SAIDA_TERMOS}")
    print("\nEXPORTAÇÃO CONCLUÍDA COM SUCESSO.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, json.JSONDecodeError) as erro:
        print(f"ERRO: {type(erro).__name__}: {erro}", file=sys.stderr)
        raise SystemExit(1)
