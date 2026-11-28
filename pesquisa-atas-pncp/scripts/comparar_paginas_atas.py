"""
Compara duas páginas da API pública de Atas do PNCP.

O script consulta duas páginas do mesmo intervalo, compara:
- estrutura dos registros (nomes de campos);
- presença e unicidade do identificador numeroControlePNCPAta;
- identificadores repetidos dentro de cada página e entre as páginas;
- metadados de paginação retornados pela API.

A API pode devolver até 500 registros por página. --amostra limita apenas
a exibição de exemplos; as verificações de identificadores e estrutura usam
todos os registros recebidos nas duas páginas.

Não utiliza credenciais e não salva os dados consultados.

Exemplo:
    py comparar_paginas_atas.py --data-inicial 20261127 --data-final 20261127
    py comparar_paginas_atas.py --data-inicial 20261127 --data-final 20261127 --pagina-1 1 --pagina-2 2 --amostra 5
"""
from __future__ import annotations

import argparse
import sys
import time
from collections import Counter
from datetime import datetime
from typing import Any

import requests

ENDPOINT = "https://pncp.gov.br/api/consulta/v1/atas"
TIMEOUT = (15, 75)
TENTATIVAS = 3
CAMPO_ID = "numeroControlePNCPAta"


def validar_data(valor: str) -> str:
    try:
        datetime.strptime(valor, "%Y%m%d")
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            "Use uma data válida no formato AAAAMMDD, por exemplo 20261127."
        ) from exc
    return valor


def consultar(parametros: dict[str, Any]) -> dict[str, Any]:
    ultimo_erro: Exception | None = None
    for tentativa in range(1, TENTATIVAS + 1):
        try:
            resposta = requests.get(
                ENDPOINT,
                params=parametros,
                headers={"Accept": "application/json"},
                timeout=TIMEOUT,
            )
            resposta.raise_for_status()
            if "json" not in resposta.headers.get("Content-Type", "").lower():
                raise ValueError(
                    "A API não retornou Content-Type identificado como JSON."
                )
            payload = resposta.json()
            if not isinstance(payload, dict) or not isinstance(payload.get("data"), list):
                raise ValueError("Estrutura inesperada: a chave 'data' não é uma lista.")
            print(
                f"Página {parametros['pagina']}: HTTP {resposta.status_code}; "
                f"{len(payload['data'])} registros recebidos."
            )
            return payload
        except (requests.Timeout, requests.ConnectionError) as exc:
            ultimo_erro = exc
            if tentativa == TENTATIVAS:
                break
            espera = 2 ** tentativa
            print(
                f"Falha temporária na página {parametros['pagina']} "
                f"({type(exc).__name__}); nova tentativa em {espera}s."
            )
            time.sleep(espera)
        except requests.HTTPError as exc:
            status = exc.response.status_code if exc.response is not None else "desconhecido"
            raise RuntimeError(
                f"Erro HTTP {status} ao consultar a página {parametros['pagina']}."
            ) from exc
    if ultimo_erro:
        raise RuntimeError(
            f"Falha de conexão após {TENTATIVAS} tentativas na página "
            f"{parametros['pagina']}: {ultimo_erro}"
        ) from ultimo_erro
    raise RuntimeError("Não foi possível concluir a consulta.")


def registros_validos(payload: dict[str, Any]) -> list[dict[str, Any]]:
    return [item for item in payload["data"] if isinstance(item, dict)]


def ids_da_pagina(registros: list[dict[str, Any]]) -> list[str]:
    return [
        str(registro[CAMPO_ID]).strip()
        for registro in registros
        if registro.get(CAMPO_ID) not in (None, "")
    ]


def repetidos(valores: list[str]) -> list[str]:
    contagem = Counter(valores)
    return sorted(valor for valor, total in contagem.items() if total > 1)


def resumo_pagina(numero: int, payload: dict[str, Any], registros: list[dict[str, Any]]) -> None:
    print(f"\n--- Metadados da página {numero} ---")
    for campo in ("totalRegistros", "totalPaginas", "numeroPagina", "paginasRestantes", "empty"):
        if campo in payload:
            print(f"{campo}: {payload[campo]}")
    campos = sorted({campo for registro in registros for campo in registro})
    print(f"Registros em formato de objeto: {len(registros)}")
    print(f"Quantidade de campos distintos: {len(campos)}")
    ids = ids_da_pagina(registros)
    print(f"Identificadores preenchidos: {len(ids)}")
    print(f"Identificadores repetidos dentro da página: {len(repetidos(ids))}")


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Compara estrutura e identificadores de duas páginas da API de Atas do PNCP."
    )
    parser.add_argument("--data-inicial", required=True, type=validar_data)
    parser.add_argument("--data-final", required=True, type=validar_data)
    parser.add_argument("--pagina-1", type=int, default=1)
    parser.add_argument("--pagina-2", type=int, default=2)
    parser.add_argument(
        "--amostra",
        type=int,
        default=5,
        help="Quantidade máxima de exemplos de identificadores exibidos (padrão: 5).",
    )
    args = parser.parse_args()

    if args.data_inicial > args.data_final:
        parser.error("--data-inicial não pode ser posterior à --data-final.")
    if args.pagina_1 < 1 or args.pagina_2 < 1:
        parser.error("Os números das páginas devem ser maiores ou iguais a 1.")
    if args.pagina_1 == args.pagina_2:
        parser.error("Informe números de página diferentes.")
    if not 1 <= args.amostra <= 50:
        parser.error("--amostra deve estar entre 1 e 50.")

    print("Comparação controlada de páginas — API de Atas do PNCP")
    print(f"Endpoint: {ENDPOINT}")
    print(f"Período de vigência consultado: {args.data_inicial} a {args.data_final}")
    print(f"Páginas: {args.pagina_1} e {args.pagina_2}")
    print("Autenticação: não utilizada (endpoint público de consulta).")
    print("As verificações abrangem todos os registros recebidos; a amostra limita apenas a exibição.")

    try:
        payloads = []
        for pagina in (args.pagina_1, args.pagina_2):
            parametros = {
                "dataInicial": args.data_inicial,
                "dataFinal": args.data_final,
                "pagina": pagina,
            }
            payloads.append(consultar(parametros))
    except (requests.RequestException, RuntimeError, ValueError) as exc:
        print(f"\nERRO: {exc}")
        return 3

    registros_1 = registros_validos(payloads[0])
    registros_2 = registros_validos(payloads[1])
    resumo_pagina(args.pagina_1, payloads[0], registros_1)
    resumo_pagina(args.pagina_2, payloads[1], registros_2)

    campos_1 = {campo for registro in registros_1 for campo in registro}
    campos_2 = {campo for registro in registros_2 for campo in registro}
    ids_1 = ids_da_pagina(registros_1)
    ids_2 = ids_da_pagina(registros_2)
    conjunto_1, conjunto_2 = set(ids_1), set(ids_2)
    intersecao = conjunto_1 & conjunto_2

    print("\n--- Comparação entre páginas ---")
    print(f"Campos presentes nas duas páginas: {len(campos_1 & campos_2)}")
    print(f"Campos exclusivos da página {args.pagina_1}: {sorted(campos_1 - campos_2)}")
    print(f"Campos exclusivos da página {args.pagina_2}: {sorted(campos_2 - campos_1)}")
    print(f"Identificadores únicos na página {args.pagina_1}: {len(conjunto_1)}")
    print(f"Identificadores únicos na página {args.pagina_2}: {len(conjunto_2)}")
    print(f"Identificadores em comum entre as páginas: {len(intersecao)}")
    print(f"Repetições internas na página {args.pagina_1}: {len(repetidos(ids_1))}")
    print(f"Repetições internas na página {args.pagina_2}: {len(repetidos(ids_2))}")

    if intersecao:
        print("ATENÇÃO: foram encontrados identificadores presentes nas duas páginas.")
        for identificador in sorted(intersecao)[:args.amostra]:
            print(f"  {identificador}")
    else:
        print("Resultado: nenhum identificador em comum foi encontrado nas duas páginas.")

    print("\nExemplos de identificadores:")
    for numero, ids in ((args.pagina_1, ids_1), (args.pagina_2, ids_2)):
        print(f"  Página {numero}:")
        for identificador in ids[:args.amostra]:
            print(f"    {identificador}")

    print("\nLimitações:")
    print("- A comparação cobre somente as duas páginas e o período informado.")
    print("- Ausência de sobreposição nesta comparação não prova ausência de duplicidades em toda a base.")
    print("- A consulta por dataInicial/dataFinal representa o filtro utilizado pelo endpoint; não deve ser confundida com atualização incremental.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
