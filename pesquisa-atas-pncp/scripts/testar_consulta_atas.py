"""
Diagnóstico estatístico de uma amostra de até 20 atas da API pública do PNCP.

A API pode devolver até 500 registros por página. Este script solicita uma única
página e analisa somente os primeiros N registros (padrão: 20), sem salvar dados.

Exemplo:
    py testar_consulta_atas.py --data-inicial 20261127 --data-final 20261127
    py testar_consulta_atas.py --data-inicial 20261127 --data-final 20261127 --amostra 20

Não utiliza credenciais e não imprime objetos completos nem dados pessoais de usuários.
"""
from __future__ import annotations

import argparse
import json
import sys
import time
from collections import Counter
from datetime import datetime
from typing import Any

import requests

ENDPOINT = "https://pncp.gov.br/api/consulta/v1/atas"
CAMPOS_DATA = (
    "dataCancelamento",
    "dataAssinatura",
    "vigenciaInicio",
    "vigenciaFim",
    "dataPublicacaoPncp",
    "dataInclusao",
    "dataAtualizacao",
    "dataAtualizacaoGlobal",
)
CAMPOS_IMPORTANTES = (
    "numeroControlePNCPAta",
    "numeroAtaRegistroPreco",
    "anoAta",
    "numeroControlePNCPCompra",
    "cancelado",
    "dataAssinatura",
    "vigenciaInicio",
    "vigenciaFim",
    "dataAtualizacaoGlobal",
    "possibilidadeAdesao",
    "cnpjOrgao",
    "nomeOrgao",
    "objetoContratacao",
)
ANO_MAXIMO_PLAUSIVEL = 2100
TENTATIVAS = 3
TIMEOUT = (15, 75)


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
        except requests.HTTPError:
            raise
    assert ultimo_erro is not None
    raise ultimo_erro


def data_parse(valor: Any) -> datetime | None:
    if not isinstance(valor, str) or not valor.strip():
        return None
    try:
        return datetime.strptime(valor[:10], "%Y-%m-%d")
    except ValueError:
        return None


def campo_resumo(registros: list[dict[str, Any]], campo: str) -> tuple[int, int]:
    nulos = sum(r.get(campo) is None for r in registros)
    vazios = sum(
        isinstance(r.get(campo), str) and not r[campo].strip()
        for r in registros
    )
    return nulos, vazios


def analisar(registros: list[Any]) -> int:
    validos = [r for r in registros if isinstance(r, dict)]
    if not validos:
        print("A amostra não contém registros em formato de objeto.")
        return 0

    amostra = validos[:]
    print(f"\nRegistros analisados: {len(amostra)}")

    campos = sorted({campo for r in amostra for campo in r})
    print(f"Quantidade de campos distintos encontrados: {len(campos)}")
    print("\nCompletude dos campos mais relevantes:")
    for campo in CAMPOS_IMPORTANTES:
        if not any(campo in r for r in amostra):
            print(f"  {campo}: AUSENTE em todos os registros")
            continue
        nulos, vazios = campo_resumo(amostra, campo)
        ausentes = sum(campo not in r for r in amostra)
        preenchidos = len(amostra) - nulos - vazios - ausentes
        print(
            f"  {campo}: preenchidos={preenchidos}, null={nulos}, "
            f"vazios={vazios}, ausentes={ausentes}"
        )

    print("\nDatas: formato inválido ou ano acima do limite de triagem")
    anomalias_data = []
    datas_validas_por_campo: dict[str, int] = {}
    for campo in CAMPOS_DATA:
        validas = 0
        for indice, registro in enumerate(amostra, start=1):
            valor = registro.get(campo)
            if valor is None or valor == "":
                continue
            parsed = data_parse(valor)
            if parsed is None:
                anomalias_data.append((indice, campo, "formato inválido"))
            else:
                validas += 1
                if parsed.year > ANO_MAXIMO_PLAUSIVEL:
                    anomalias_data.append((indice, campo, f"ano {parsed.year}"))
        datas_validas_por_campo[campo] = validas
    for campo, total in datas_validas_por_campo.items():
        print(f"  {campo}: {total} datas interpretáveis")
    print(f"  Anomalias de data encontradas: {len(anomalias_data)}")
    for indice, campo, motivo in anomalias_data[:10]:
        print(f"    registro {indice}: {campo} — {motivo}")

    cancelamentos = Counter(str(r.get("cancelado")) for r in amostra)
    adesao = Counter(
        "null" if r.get("possibilidadeAdesao") is None
        else str(r.get("possibilidadeAdesao"))
        for r in amostra
    )
    orgaos = {
        str(r.get("cnpjOrgao"))
        for r in amostra
        if r.get("cnpjOrgao") not in (None, "")
    }
    nomes_orgaos = {
        str(r.get("nomeOrgao"))
        for r in amostra
        if r.get("nomeOrgao") not in (None, "")
    }

    ids = [
        r.get("numeroControlePNCPAta")
        for r in amostra
        if r.get("numeroControlePNCPAta") not in (None, "")
    ]
    repetidos = len(ids) - len(set(ids))

    print("\nDistribuições observadas na amostra:")
    print(f"  cancelado: {dict(cancelamentos)}")
    print(f"  possibilidadeAdesao: {dict(adesao)}")
    print(f"  CNPJs de órgãos distintos: {len(orgaos)}")
    print(f"  Nomes de órgãos distintos: {len(nomes_orgaos)}")
    print(f"  Identificadores de ata preenchidos: {len(ids)}")
    print(f"  Identificadores de ata repetidos na amostra: {repetidos}")

    print("\nExemplos limitados para conferência:")
    for indice, registro in enumerate(amostra[:3], start=1):
        print(f"  Registro {indice}:")
        for campo in (
            "numeroControlePNCPAta",
            "numeroAtaRegistroPreco",
            "vigenciaInicio",
            "vigenciaFim",
            "dataAtualizacaoGlobal",
            "cancelado",
            "possibilidadeAdesao",
            "cnpjOrgao",
            "nomeOrgao",
        ):
            if campo in registro:
                valor = registro[campo]
                texto = json.dumps(valor, ensure_ascii=False)
                if len(texto) > 120:
                    texto = texto[:120] + "... [truncado]"
                print(f"    {campo} = {texto}")

    print("\nLimitações:")
    print("  - Esta é uma amostra dos primeiros registros de uma única página.")
    print("  - Ausência ou nulidade não equivale a valor falso ou proibido.")
    print("  - Ano acima de 2100 é sinal de triagem, não correção automática.")
    print("  - Duplicidade foi verificada somente dentro desta amostra.")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Analisa uma amostra limitada da API pública de Atas do PNCP."
    )
    parser.add_argument("--data-inicial", required=True, type=validar_data)
    parser.add_argument("--data-final", required=True, type=validar_data)
    parser.add_argument("--pagina", type=int, default=1)
    parser.add_argument("--amostra", type=int, default=20)
    args = parser.parse_args()

    if args.data_inicial > args.data_final:
        parser.error("--data-inicial não pode ser posterior a --data-final.")
    if args.pagina < 1:
        parser.error("--pagina deve ser maior ou igual a 1.")
    if not 1 <= args.amostra <= 100:
        parser.error("--amostra deve estar entre 1 e 100.")

    parametros = {
        "dataInicial": args.data_inicial,
        "dataFinal": args.data_final,
        "pagina": args.pagina,
    }
    print("Diagnóstico amostral da API de Consulta do PNCP")
    print(f"Endpoint: {ENDPOINT}")
    print(f"Parâmetros: {parametros}")
    print(f"Registros a analisar: até {args.amostra}")
    print("Autenticação: não utilizada (endpoint público de consulta).")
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
        print("ERRO: estrutura inesperada; chave 'data' não contém uma lista.")
        return 6

    for campo in ("totalRegistros", "totalPaginas", "numeroPagina", "paginasRestantes"):
        if campo in payload:
            print(f"{campo}: {payload[campo]}")
    dados_pagina = payload["data"]
    print(f"Registros devolvidos pela API nesta página: {len(dados_pagina)}")
    return analisar(dados_pagina[:args.amostra])


if __name__ == "__main__":
    sys.exit(main())
