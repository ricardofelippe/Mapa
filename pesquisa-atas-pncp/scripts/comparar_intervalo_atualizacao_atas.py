"""
Compara a consulta por intervalo com a união das consultas diárias do PNCP.

Exemplo:
    py comparar_intervalo_atualizacao_atas.py --data-inicial 20261126 --data-final 20261127

O script percorre todas as páginas de cada consulta, compara os conjuntos de
numeroControlePNCPAta e verifica se a dataAtualizacaoGlobal corresponde ao dia
consultado. Não altera nem normaliza os registros da API.
"""
from __future__ import annotations

import argparse
from collections import Counter
from datetime import datetime, timedelta
import json
import sys
import time
from typing import Any

import requests

ENDPOINT = "https://pncp.gov.br/api/consulta/v1/atas/atualizacao"
TIMEOUT = (15, 75)
TENTATIVAS = 3
TAMANHO_PAGINA = 500


def validar_data(valor: str) -> str:
    try:
        datetime.strptime(valor, "%Y%m%d")
    except ValueError as exc:
        raise argparse.ArgumentTypeError("Use AAAAMMDD, por exemplo 20261127.") from exc
    return valor


def obter_payload(data_inicial: str, data_final: str, pagina: int) -> dict[str, Any]:
    params = {
        "dataInicial": data_inicial,
        "dataFinal": data_final,
        "pagina": pagina,
    }
    ultimo_erro: Exception | None = None
    for tentativa in range(1, TENTATIVAS + 1):
        try:
            resposta = requests.get(
                ENDPOINT,
                params=params,
                headers={"Accept": "application/json"},
                timeout=TIMEOUT,
            )
            resposta.raise_for_status()
            if "json" not in resposta.headers.get("Content-Type", "").lower():
                raise ValueError(f"Resposta não JSON para {params}: {resposta.headers.get('Content-Type')}")
            payload = resposta.json()
            if not isinstance(payload, dict) or not isinstance(payload.get("data"), list):
                raise ValueError(f"Estrutura inesperada para {params}.")
            return payload
        except (requests.Timeout, requests.ConnectionError, requests.HTTPError) as exc:
            ultimo_erro = exc
            if tentativa < TENTATIVAS:
                espera = 2 ** tentativa
                print(f"  Falha temporária ({type(exc).__name__}); nova tentativa em {espera}s.")
                time.sleep(espera)
        except ValueError:
            raise
    assert ultimo_erro is not None
    raise ultimo_erro


def coletar(data_inicial: str, data_final: str, rotulo: str) -> list[dict[str, Any]]:
    print(f"\nColetando {rotulo}: {data_inicial} a {data_final}")
    primeira = obter_payload(data_inicial, data_final, 1)
    total_paginas = primeira.get("totalPaginas")
    total_registros = primeira.get("totalRegistros")
    if not isinstance(total_paginas, int) or total_paginas < 1:
        if total_registros == 0:
            print("  Consulta sem registros.")
            return []
        raise ValueError(f"totalPaginas inválido: {total_paginas!r}")

    registros: list[dict[str, Any]] = []
    metadados_inconsistentes = False
    for pagina in range(1, total_paginas + 1):
        payload = primeira if pagina == 1 else obter_payload(data_inicial, data_final, pagina)
        if payload.get("totalPaginas") != total_paginas or payload.get("totalRegistros") != total_registros:
            metadados_inconsistentes = True
        lote = payload["data"]
        if not all(isinstance(item, dict) for item in lote):
            raise ValueError(f"Página {pagina} contém item que não é objeto.")
        registros.extend(lote)
        print(f"  Página {pagina}/{total_paginas}: {len(lote)} registros")
        time.sleep(0.15)

    print(f"  Total informado pela API: {total_registros}")
    print(f"  Total efetivamente recebido: {len(registros)}")
    if metadados_inconsistentes:
        print("  ALERTA: os metadados de paginação mudaram durante a coleta.")
    if len(registros) != total_registros:
        print("  ALERTA: quantidade recebida difere do total informado.")
    return registros


def ids_e_duplicados(registros: list[dict[str, Any]]) -> tuple[set[str], list[str], int]:
    ids = [
        str(r["numeroControlePNCPAta"])
        for r in registros
        if r.get("numeroControlePNCPAta") not in (None, "")
    ]
    contagem = Counter(ids)
    return set(ids), sorted(k for k, v in contagem.items() if v > 1), len(ids)


def main() -> int:
    parser = argparse.ArgumentParser(description="Compara consultas diárias e consulta por intervalo.")
    parser.add_argument("--data-inicial", required=True, type=validar_data)
    parser.add_argument("--data-final", required=True, type=validar_data)
    args = parser.parse_args()
    inicio = datetime.strptime(args.data_inicial, "%Y%m%d").date()
    fim = datetime.strptime(args.data_final, "%Y%m%d").date()
    if inicio > fim:
        parser.error("--data-inicial não pode ser posterior a --data-final.")
    dias = (fim - inicio).days + 1
    if dias > 7:
        parser.error("Por segurança, compare no máximo 7 dias por execução.")

    print("COMPARAÇÃO INTEGRAL — ATUALIZAÇÃO GLOBAL DE ATAS")
    print(f"Endpoint: {ENDPOINT}")
    print(f"Intervalo: {args.data_inicial} a {args.data_final} ({dias} dia(s))")
    print("A coleta percorre todas as páginas; não aplica filtro de possibilidadeAdesao.")

    registros_diarios: list[dict[str, Any]] = []
    for deslocamento in range(dias):
        dia = (inicio + timedelta(days=deslocamento)).strftime("%Y%m%d")
        registros_diarios.extend(coletar(dia, dia, f"consulta diária {dia}"))

    registros_intervalo = coletar(args.data_inicial, args.data_final, "consulta por intervalo")

    ids_diarios, dup_diarios, preenchidos_diarios = ids_e_duplicados(registros_diarios)
    ids_intervalo, dup_intervalo, preenchidos_intervalo = ids_e_duplicados(registros_intervalo)
    ids_ausentes_diarios = sorted(ids_intervalo - ids_diarios)
    ids_extras_diarios = sorted(ids_diarios - ids_intervalo)

    datas_fora = [
        r.get("dataAtualizacaoGlobal")
        for r in registros_intervalo
        if not (
            isinstance(r.get("dataAtualizacaoGlobal"), str)
            and args.data_inicial[:4] + "-" + args.data_inicial[4:6] + "-" + args.data_inicial[6:8]
            <= r["dataAtualizacaoGlobal"]
            <= args.data_final[:4] + "-" + args.data_final[4:6] + "-" + args.data_final[6:8]
        )
    ]

    print("\n" + "=" * 64)
    print("RESULTADO DA COMPARAÇÃO")
    print(f"Registros recebidos nas consultas diárias: {len(registros_diarios)}")
    print(f"IDs preenchidos nas consultas diárias: {preenchidos_diarios}")
    print(f"IDs únicos nas consultas diárias: {len(ids_diarios)}")
    print(f"Duplicidades nas consultas diárias: {len(dup_diarios)}")
    print(f"Registros recebidos na consulta por intervalo: {len(registros_intervalo)}")
    print(f"IDs preenchidos no intervalo: {preenchidos_intervalo}")
    print(f"IDs únicos no intervalo: {len(ids_intervalo)}")
    print(f"Duplicidades no intervalo: {len(dup_intervalo)}")
    print(f"IDs presentes no intervalo, mas ausentes na união diária: {len(ids_ausentes_diarios)}")
    print(f"IDs presentes na união diária, mas ausentes no intervalo: {len(ids_extras_diarios)}")
    print(f"Registros do intervalo com dataAtualizacaoGlobal fora da janela: {len(datas_fora)}")

    iguais = (
        ids_diarios == ids_intervalo
        and not dup_diarios
        and not dup_intervalo
        and not datas_fora
        and preenchidos_diarios == len(registros_diarios)
        and preenchidos_intervalo == len(registros_intervalo)
    )
    print("\nCONCLUSÃO:")
    if iguais:
        print("[OK] Os conjuntos de IDs coincidem integralmente, sem duplicidades ou datas fora da janela.")
    else:
        print("[ATENÇÃO] Há diferenças ou limitações; examine os indicadores acima antes de concluir.")
    if ids_ausentes_diarios:
        print("Exemplos de IDs ausentes na união diária:", ids_ausentes_diarios[:5])
    if ids_extras_diarios:
        print("Exemplos de IDs extras na união diária:", ids_extras_diarios[:5])
    if datas_fora:
        print("Exemplos de datas fora da janela:", datas_fora[:5])
    print("\nLimitação: igualdade nesta janela não comprova estabilidade histórica ou futura da paginação.")
    return 0 if iguais else 2


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (requests.RequestException, ValueError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}")
        sys.exit(3)
