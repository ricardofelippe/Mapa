"""
Diagnóstico controlado da API pública de consulta de Atas do PNCP.

Exemplos:
    python testar_consulta_atas.py --data-inicial 20261127 --data-final 20261127
    python testar_consulta_atas.py --data-inicial 20261127 --data-final 20261127 --pagina 2

Mostra estrutura, tipos, campos vazios e uma amostra limitada dos valores.
Não utiliza credenciais, não grava arquivos e não imprime a resposta integral.
"""
from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from typing import Any

import requests

BASE_URL = "https://pncp.gov.br/api/consulta"
ENDPOINT = f"{BASE_URL}/v1/atas"
MAX_VALUE_LENGTH = 180

CAMPOS_DE_INTERESSE = (
    "numeroControlePNCPAta",
    "numeroAtaRegistroPreco",
    "anoAta",
    "numeroControlePNCPCompra",
    "cancelado",
    "dataCancelamento",
    "dataAssinatura",
    "vigenciaInicio",
    "vigenciaFim",
    "dataPublicacaoPncp",
    "dataInclusao",
    "dataAtualizacao",
    "dataAtualizacaoGlobal",
    "possibilidadeAdesao",
    "objetoContratacao",
    "cnpjOrgao",
    "nomeOrgao",
    "cnpjOrgaoSubrogado",
    "nomeOrgaoSubrogado",
    "codigoUnidadeOrgao",
    "nomeUnidadeOrgao",
    "codigoUnidadeOrgaoSubrogado",
    "nomeUnidadeOrgaoSubrogado",
)


def validar_data(valor: str) -> str:
    try:
        datetime.strptime(valor, "%Y%m%d")
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            "Use uma data válida no formato AAAAMMDD, por exemplo 20261127."
        ) from exc
    return valor


def resumir_valor(valor: Any) -> str:
    if valor is None:
        return "null"
    if isinstance(valor, (dict, list)):
        texto = json.dumps(valor, ensure_ascii=False, separators=(",", ":"))
    else:
        texto = repr(valor)
    if len(texto) > MAX_VALUE_LENGTH:
        texto = texto[:MAX_VALUE_LENGTH] + "... [truncado]"
    return texto


def tipo_valor(valor: Any) -> str:
    if valor is None:
        return "null"
    if isinstance(valor, bool):
        return "bool"
    if isinstance(valor, dict):
        return "objeto"
    if isinstance(valor, list):
        return "lista"
    if isinstance(valor, int):
        return "int"
    if isinstance(valor, float):
        return "float"
    if isinstance(valor, str):
        return "string"
    return type(valor).__name__


def resumir_registro(registro: dict[str, Any]) -> None:
    print("\nAmostra dos valores do primeiro registro:")
    campos = list(CAMPOS_DE_INTERESSE)
    campos.extend(c for c in registro.keys() if c not in campos)

    for campo in campos:
        if campo not in registro:
            continue
        valor = registro[campo]
        print(f"  {campo} [{tipo_valor(valor)}] = {resumir_valor(valor)}")

    ausentes = [campo for campo in CAMPOS_DE_INTERESSE if campo not in registro]
    if ausentes:
        print("\nCampos de interesse ausentes no primeiro registro:")
        for campo in ausentes:
            print(f"  - {campo}")

    nulos = [campo for campo, valor in registro.items() if valor is None]
    vazios = [
        campo for campo, valor in registro.items()
        if isinstance(valor, str) and not valor.strip()
    ]
    listas_vazias = [
        campo for campo, valor in registro.items()
        if isinstance(valor, (list, dict)) and len(valor) == 0
    ]

    print("\nQualidade dos campos no primeiro registro:")
    print(f"  Campos totais: {len(registro)}")
    print(f"  Campos null: {len(nulos)}")
    print(f"  Strings vazias: {len(vazios)}")
    print(f"  Listas/objetos vazios: {len(listas_vazias)}")
    if nulos:
        print("  null: " + ", ".join(nulos))
    if vazios:
        print("  strings vazias: " + ", ".join(vazios))
    if listas_vazias:
        print("  estruturas vazias: " + ", ".join(listas_vazias))


def resumir_resposta(payload: Any) -> int:
    if not isinstance(payload, dict):
        print(f"ERRO: esperava objeto JSON; recebi {type(payload).__name__}.")
        return 2

    print("\nChaves de nível superior:")
    for chave in payload:
        print(f"  - {chave}")

    registros = payload.get("data")
    if not isinstance(registros, list):
        print("\nERRO: a chave 'data' está ausente ou não contém uma lista.")
        print("Amostra limitada da resposta:")
        print(json.dumps(payload, ensure_ascii=False)[:1500])
        return 2

    print(f"\nRegistros recebidos nesta página: {len(registros)}")
    for campo in ("totalRegistros", "totalPaginas", "numeroPagina", "paginasRestantes", "empty"):
        if campo in payload:
            print(f"{campo}: {payload[campo]}")

    if not registros:
        print("\nA consulta não retornou registros para o intervalo informado.")
        return 0

    primeiro = registros[0]
    if not isinstance(primeiro, dict):
        print(f"\nERRO: primeiro elemento não é objeto: {type(primeiro).__name__}.")
        return 2

    resumir_registro(primeiro)

    # Verifica se a página contém identificadores repetidos, sem imprimir registros.
    identificadores = [
        item.get("numeroControlePNCPAta")
        for item in registros
        if isinstance(item, dict) and item.get("numeroControlePNCPAta")
    ]
    repetidos = len(identificadores) - len(set(identificadores))
    print("\nVerificação simples da página:")
    print(f"  Identificadores numeroControlePNCPAta encontrados: {len(identificadores)}")
    print(f"  Identificadores repetidos nesta página: {repetidos}")

    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Inspeciona uma página da API pública de Atas do PNCP."
    )
    parser.add_argument("--data-inicial", required=True, type=validar_data)
    parser.add_argument("--data-final", required=True, type=validar_data)
    parser.add_argument("--pagina", type=int, default=1)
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
