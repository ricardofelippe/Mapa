"""Produz diagnóstico exploratório das descrições de objetos das atas do PNCP.

Entrada local: dados/atas_classificacao.json
Saídas locais: dados/diagnostico_objetos.json e dados/termos_objetos.json

Não classifica nem altera os registros. Serve para construir uma taxonomia
genérica baseada nas descrições reais e submetê-la à validação humana.
"""
from __future__ import annotations

import json
import re
import sys
import unicodedata
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any

PASTA_PROJETO = Path(__file__).resolve().parents[1]
PASTA_DADOS = PASTA_PROJETO / "dados"
ENTRADA = PASTA_DADOS / "atas_classificacao.json"
SAIDA_DIAGNOSTICO = PASTA_DADOS / "diagnostico_objetos.json"
SAIDA_TERMOS = PASTA_DADOS / "termos_objetos.json"

IGNORAR = {
    "a", "à", "ao", "aos", "as", "com", "da", "das", "de", "do", "dos",
    "e", "em", "entre", "na", "nas", "no", "nos", "o", "os", "ou",
    "para", "por", "sem", "sob", "um", "uma", "uns", "umas",
    "aquisição", "aquisicao", "contratação", "contratacao", "registro",
    "preços", "precos", "preço", "preco", "eventual", "futura", "futuro",
    "fornecimento", "fornecer", "serviço", "servicos", "serviço",
    "serviços", "objeto", " visando", "destinado", "destinada",
}


def normalizar(texto: str) -> str:
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    texto = texto.casefold()
    texto = re.sub(r"[^a-z0-9]+", " ", texto)
    return " ".join(texto.split())


def ler_registros() -> list[dict[str, Any]]:
    if not ENTRADA.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {ENTRADA}")
    documento = json.loads(ENTRADA.read_text(encoding="utf-8"))
    if not isinstance(documento, dict) or not isinstance(documento.get("registros"), list):
        raise ValueError("Estrutura inválida: esperado objeto com lista 'registros'.")
    if not all(isinstance(x, dict) for x in documento["registros"]):
        raise ValueError("Há registros em formato inválido.")
    return documento["registros"]


def gravar(caminho: Path, conteudo: dict[str, Any]) -> None:
    caminho.write_text(
        json.dumps(conteudo, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )


def main() -> int:
    registros = ler_registros()
    descricoes: Counter[str] = Counter()
    sem_descricao = 0

    for registro in registros:
        descricao = registro.get("objetoContratacao")
        if not isinstance(descricao, str) or not descricao.strip():
            sem_descricao += 1
            continue
        descricoes[descricao.strip()] += 1

    itens = [
        {
            "id": f"OBJ-{i:05d}",
            "descricaoOriginal": descricao,
            "descricaoNormalizada": normalizar(descricao),
            "quantidadeAtas": quantidade,
            "objetoGenerico": None,
            "detalhesSugeridos": [],
            "statusClassificacao": "pendente",
        }
        for i, (descricao, quantidade) in enumerate(
            sorted(descricoes.items(), key=lambda x: (-x[1], normalizar(x[0]))),
            start=1,
        )
    ]

    frequencia = Counter()
    for descricao in descricoes:
        frequencia.update(
            termo for termo in normalizar(descricao).split()
            if len(termo) >= 3 and termo not in IGNORAR and not termo.isdigit()
        )

    termos = [
        {"termo": termo, "frequenciaDescricoes": quantidade}
        for termo, quantidade in sorted(
            frequencia.items(), key=lambda x: (-x[1], x[0])
        )
    ]

    agora = datetime.now().astimezone().isoformat(timespec="seconds")
    gravar(SAIDA_DIAGNOSTICO, {
        "metadados": {
            "versao": 1,
            "geradoEm": agora,
            "fonte": ENTRADA.name,
            "quantidadeAtasAnalisadas": len(registros),
            "quantidadeDescricoesDistintas": len(itens),
            "quantidadeRegistrosSemDescricao": sem_descricao,
            "observacao": (
                "Diagnóstico exploratório. Nenhum objeto genérico foi atribuído "
                "automaticamente. Descrições originais permanecem preservadas."
            ),
        },
        "descricoes": itens,
    })
    gravar(SAIDA_TERMOS, {
        "metadados": {
            "versao": 1,
            "geradoEm": agora,
            "fonte": ENTRADA.name,
            "observacao": "Frequência de termos entre descrições distintas.",
        },
        "termos": termos,
    })

    print("DIAGNÓSTICO DE OBJETOS — PNCP")
    print("-----------------------------")
    print(f"Atas analisadas: {len(registros):,}")
    print(f"Descrições distintas: {len(itens):,}")
    print(f"Registros sem descrição: {sem_descricao:,}")
    print(f"Termos identificados: {len(termos):,}")
    print(f"Arquivo: {SAIDA_DIAGNOSTICO}")
    print(f"Arquivo: {SAIDA_TERMOS}")
    print("\nDIAGNÓSTICO GERADO COM SUCESSO.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, json.JSONDecodeError) as erro:
        print(f"ERRO: {type(erro).__name__}: {erro}", file=sys.stderr)
        raise SystemExit(1)
