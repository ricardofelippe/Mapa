"""
Teste controlado do endpoint de atas por data de atualização global do PNCP.

Faz uma chamada por execução e analisa a página solicitada.
Opcionalmente, exporta a resposta completa da página para JSON, sem credenciais.

Exemplos:
    py testar_atualizacao_atas.py --data-inicial 20261127 --data-final 20261127
    py testar_atualizacao_atas.py --data-inicial 20261127 --data-final 20261127 --pagina 1 --amostra 20
    py testar_atualizacao_atas.py --data-inicial 20261127 --data-final 20261127 --pagina 1 --amostra 500 --exportar dados_pncp/pagina_1.json
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys
import time
from collections import Counter
from datetime import datetime
from typing import Any

import requests

ENDPOINT = "https://pncp.gov.br/api/consulta/v1/atas/atualizacao"
TIMEOUT = (15, 75)
TENTATIVAS = 3

CAMPOS_ANALISADOS = (
    "numeroControlePNCPAta",
    "numeroAtaRegistroPreco",
    "anoAta",
    "numeroControlePNPCCompra",
    "cancelado",
    "dataAssinatura",
    "vigenciaInicio",
    "vigenciaFim",
    "dataAtualizacao",
    "dataAtualizacaoGlobal",
    "possibilidadeAdesao",
    "objetoContratacao",
    "cnpjOrgao",
    "nomeOrgao",
)


def validar_data(valor: str) -> str:
    try:
        datetime.strptime(valor, "%Y%m%d")
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            "Use uma data válida no formato AAAAMMDD, por exemplo 20261127."
        ) from exc
    return valor


def requisitar(parametros: dict[str, Any]) -> requests.Response:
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
            return resposta
        except (requests.Timeout, requests.ConnectionError) as exc:
            ultimo_erro = exc
            if tentativa == TENTATIVAS:
                break
            espera = 2 ** tentativa
            print(
                f"Falha temporária ({type(exc).__name__}); "
                f"nova tentativa em {espera}s ({tentativa + 1}/{TENTATIVAS})."
            )
            time.sleep(espera)
    assert ultimo_erro is not None
    raise ultimo_erro


def analisar(registros: list[Any], limite: int) -> None:
    amostra = [r for r in registros[:limite] if isinstance(r, dict)]
    print(f"\nRegistros analisados: {len(amostra)}")
    if not amostra:
        print("A página não contém registros em formato de objeto.")
        return

    campos = sorted({campo for registro in amostra for campo in registro})
    print(f"Quantidade de campos distintos na amostra: {len(campos)}")

    print("\nPresença e preenchimento dos campos relevantes:")
    for campo in CAMPOS_ANALISADOS:
        presentes = sum(campo in r for r in amostra)
        preenchidos = sum(r.get(campo) not in (None, "") for r in amostra)
        nulos = sum(campo in r and r[campo] is None for r in amostra)
        print(
            f"  {campo}: presentes={presentes}/{len(amostra)}, "
            f"preenchidos={preenchidos}, null={nulos}"
        )

    adesao = Counter(
        "ausente" if "possibilidadeAdesao" not in r
        else "null" if r["possibilidadeAdesao"] is None
        else str(r["possibilidadeAdesao"])
        for r in amostra
    )
    ids = [
        r.get("numeroControlePNCPAta")
        for r in amostra
        if r.get("numeroControlePNCPAta") not in (None, "")
    ]
    print("\nIndicadores:")
    print(f"  Distribuição de possibilidadeAdesao: {dict(adesao)}")
    print(f"  Identificadores preenchidos: {len(ids)}")
    print(f"  Identificadores repetidos na amostra: {len(ids) - len(set(ids))}")

    print("\nExemplos resumidos (até 3 registros):")
    for indice, registro in enumerate(amostra[:3], start=1):
        print(f"  Registro {indice}:")
        for campo in (
            "numeroControlePNCPAta",
            "dataAtualizacaoGlobal",
            "possibilidadeAdesao",
            "objetoContratacao",
            "nomeOrgao",
        ):
            if campo in registro:
                valor = json.dumps(registro[campo], ensure_ascii=False)
                if len(valor) > 180:
                    valor = valor[:180] + "... [truncado]"
                print(f"    {campo}: {valor}")

    print("\nLimitações:")
    print("  - Uma única página foi consultada.")
    print("  - A análise considera somente os primeiros registros da página.")
    print("  - Este teste não comprova cobertura integral nem ausência global de duplicidades.")
    print("  - Valores nulos/ausentes de possibilidadeAdesao não são tratados como False.")


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Testa uma amostra do endpoint de atualização global de atas do PNCP."
    )
    parser.add_argument("--data-inicial", required=True, type=validar_data)
    parser.add_argument("--data-final", required=True, type=validar_data)
    parser.add_argument("--pagina", type=int, default=1)
    parser.add_argument("--amostra", type=int, default=20)
    parser.add_argument(
        "--exportar",
        type=Path,
        help="Caminho do arquivo JSON para exportar todos os registros da página.",
    )
    args = parser.parse_args()

    if args.data_inicial > args.data_final:
        parser.error("--data-inicial não pode ser posterior a --data-final.")
    if args.pagina < 1:
        parser.error("--pagina deve ser maior ou igual a 1.")
    if not 1 <= args.amostra <= 500:
        parser.error("--amostra deve estar entre 1 e 500.")

    parametros = {
        "dataInicial": args.data_inicial,
        "dataFinal": args.data_final,
        "pagina": args.pagina,
    }

    print("TESTE DO ENDPOINT DE ATUALIZAÇÃO GLOBAL DE ATAS")
    print(f"Endpoint: {ENDPOINT}")
    print(f"Parâmetros: {parametros}")
    print(f"Limite de análise: {args.amostra} registros")
    print("Autenticação: não utilizada (API pública de consulta).")
    print(f"Timeout: conexão={TIMEOUT[0]}s; leitura={TIMEOUT[1]}s")
    print(f"Tentativas máximas: {TENTATIVAS}")

    try:
        resposta = requisitar(parametros)
    except requests.RequestException as exc:
        print(f"\nERRO de conexão/HTTP: {type(exc).__name__}: {exc}")
        return 3

    print(f"\nHTTP: {resposta.status_code}")
    print(f"Content-Type: {resposta.headers.get('Content-Type', '(ausente)')}")
    if "json" not in resposta.headers.get("Content-Type", "").lower():
        print("ERRO: resposta não identificada como JSON.")
        return 4
    try:
        payload = resposta.json()
    except ValueError:
        print("ERRO: não foi possível interpretar a resposta como JSON.")
        return 5
    if not isinstance(payload, dict) or not isinstance(payload.get("data"), list):
        print("ERRO: estrutura inesperada; a chave 'data' não contém uma lista.")
        print(f"Chaves recebidas: {list(payload) if isinstance(payload, dict) else type(payload).__name__}")
        return 6

    for campo in ("totalRegistros", "totalPaginas", "numeroPagina", "paginasRestantes", "empty"):
        if campo in payload:
            print(f"{campo}: {payload[campo]}")
    registros = payload["data"]
    print(f"Registros devolvidos nesta página: {len(registros)}")

    if args.exportar:
        documento = {
            "metadados": {
                "endpoint": ENDPOINT,
                "parametros": parametros,
                "exportadoEm": datetime.now().astimezone().isoformat(),
                "httpStatus": resposta.status_code,
                "totalRegistros": payload.get("totalRegistros"),
                "totalPaginas": payload.get("totalPaginas"),
                "numeroPagina": payload.get("numeroPagina", args.pagina),
                "paginasRestantes": payload.get("paginasRestantes"),
                "quantidadeRegistrosNaPagina": len(registros),
            },
            "registros": registros,
        }
        try:
            args.exportar.parent.mkdir(parents=True, exist_ok=True)
            args.exportar.write_text(
                json.dumps(documento, ensure_ascii=False, indent=2) + "\\n",
                encoding="utf-8",
            )
        except OSError as exc:
            print(f"ERRO ao exportar JSON: {type(exc).__name__}: {exc}")
            return 7
        print(f"JSON completo exportado para: {args.exportar}")
        print(f"Registros incluídos no arquivo: {len(registros)}")

    analisar(registros, args.amostra)
    return 0


if __name__ == "__main__":
    sys.exit(main())
