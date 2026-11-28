"""
Diagnóstico controlado da API pública de consulta de Atas do PNCP.

Exemplo:
    python testar_consulta_atas.py --data-inicial 20261127 --data-final 20261127

Não utiliza credenciais. Não grava arquivos. Não imprime registros completos.
"""
from __future__ import annotations

import argparse
import json
import sys
from typing import Any

import requests

BASE_URL = "https://pncp.gov.br/api/consulta"
ENDPOINT = f"{BASE_URL}/v1/atas"


def validar_data(valor: str) -> str:
    if len(valor) != 8 or not valor.isdigit():
        raise argparse.ArgumentTypeError("Use o formato AAAAMMDD, por exemplo 20261127.")
    return valor


def resumir_resposta(payload: Any) -> int:
    if not isinstance(payload, dict):
        print(f"ERRO: esperava objeto JSON; recebi {type(payload).__name__}.")
        return 2

    print("\nChaves de nível superior:")
    for chave in payload.keys():
        print(f"  - {chave}")

    registros = payload.get("data")
    if registros is None:
        print("\nA resposta não contém a chave 'data'.")
        print("Amostra da resposta (limitada):")
        print(json.dumps(payload, ensure_ascii=False)[:1500])
        return 2

    if not isinstance(registros, list):
        print(f"\nERRO: 'data' deveria ser lista; veio {type(registros).__name__}.")
        return 2

    print(f"\nRegistros recebidos nesta página: {len(registros)}")
    for campo in ("totalRegistros", "totalPaginas", "numeroPagina", "paginasRestantes", "empty"):
        if campo in payload:
            print(f"{campo}: {payload[campo]}")

    if registros:
        primeiro = registros[0]
        if isinstance(primeiro, dict):
            print("\nCampos do primeiro registro:")
            for campo in primeiro.keys():
                print(f"  - {campo}")
        else:
            print(f"\nERRO: o primeiro elemento de 'data' não é objeto: {type(primeiro).__name__}.")
            return 2
    else:
        print("\nA consulta não retornou registros para o intervalo informado.")

    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Testa uma página da API pública de Atas do PNCP.")
    parser.add_argument("--data-inicial", required=True, type=validar_data, help="Data inicial no formato AAAAMMDD.")
    parser.add_argument("--data-final", required=True, type=validar_data, help="Data final no formato AAAAMMDD.")
    parser.add_argument("--pagina", type=int, default=1, help="Página a consultar (padrão: 1).")
    args = parser.parse_args()

    if args.data_inicial > args.data_final:
        parser.error("--data-inicial não pode ser posterior a --data-final.")
    if args.pagina < 1:
        parser.error("--pagina deve ser maior ou igual a 1.")

    parametros = {
        "dataInicial": args.data_inicial,
        "dataFinal": args.data_final,
        "pagina": args.pagina,
    }

    print("Diagnóstico da API de Consulta do PNCP")
    print(f"Endpoint: {ENDPOINT}")
    print(f"Parâmetros: {parametros}")
    print("Autenticação: não utilizada (endpoint público de consulta).")

    try:
        resposta = requests.get(
            ENDPOINT,
            params=parametros,
            headers={"Accept": "application/json"},
            timeout=(10, 45),
        )
    except requests.RequestException as exc:
        print(f"\nERRO de conexão: {type(exc).__name__}: {exc}")
        return 3

    print(f"\nHTTP: {resposta.status_code}")
    print(f"Content-Type: {resposta.headers.get('Content-Type', '(ausente)')}")

    if not resposta.ok:
        print("A API respondeu com erro HTTP.")
        print(resposta.text[:1500])
        return 4

    if "json" not in resposta.headers.get("Content-Type", "").lower():
        print("ERRO: a resposta não foi identificada como JSON.")
        print(resposta.text[:1500])
        return 5

    try:
        payload = resposta.json()
    except ValueError:
        print("ERRO: não foi possível interpretar a resposta como JSON.")
        print(resposta.text[:1500])
        return 6

    return resumir_resposta(payload)


if __name__ == "__main__":
    sys.exit(main())
