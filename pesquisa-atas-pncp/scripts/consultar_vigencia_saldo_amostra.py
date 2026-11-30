"""Consulta simplificada de possibilidade de adesão e validade de atas no PNCP.

Entrada: dados/atas_interesse.json
Saídas: dados/diagnostico_vigencia_saldo_amostra.json e .csv

Consulta somente o detalhe oficial de cada ata (GET). Não consulta contratos,
empenhos ou documentos e não calcula saldo. O quantitativo registrado só é
exibido se estiver explicitamente disponível no retorno da fonte.
"""
from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import time
from datetime import date, datetime
from pathlib import Path
from typing import Any

import requests

ROOT = Path(__file__).resolve().parents[1]
ENTRADA = ROOT / "dados" / "atas_interesse.json"
SAIDA_JSON = ROOT / "dados" / "diagnostico_vigencia_saldo_amostra.json"
SAIDA_CSV = ROOT / "dados" / "diagnostico_vigencia_saldo_amostra.csv"
BASE = "https://pncp.gov.br/api/pncp"
TIMEOUT = (15, 60)
PADRAO_ATA = re.compile(
    r"^(?P<cnpj>\d{14})-1-(?P<compra>\d{1,6})/(?P<ano>\d{4})-(?P<ata>\d{6})$"
)


def carregar() -> list[dict[str, Any]]:
    if not ENTRADA.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {ENTRADA}")
    doc = json.loads(ENTRADA.read_text(encoding="utf-8"))
    if not isinstance(doc, dict) or not isinstance(doc.get("resultados"), list):
        raise ValueError("Estrutura inválida: esperado JSON com lista 'resultados'.")
    return doc["resultados"]


def selecionar(resultados: list[dict[str, Any]], limite: int | None) -> list[dict[str, Any]]:
    """Seleciona atas distintas, distribuídas entre os grupos prioritários."""
    por_grupo: dict[str, list[dict[str, Any]]] = {}
    vistos: dict[str, set[str]] = {}
    for registro in resultados:
        ata_id = registro.get("numeroControlePNCPAta")
        if not isinstance(ata_id, str):
            continue
        for grupo in registro.get("gruposIdentificados") or []:
            nome = str(grupo.get("nome") or grupo.get("id") or "Sem grupo")
            por_grupo.setdefault(nome, [])
            vistos.setdefault(nome, set())
            if ata_id not in vistos[nome]:
                por_grupo[nome].append(registro)
                vistos[nome].add(ata_id)

    escolhidas: list[dict[str, Any]] = []
    ids: set[str] = set()
    maximo = max((len(lista) for lista in por_grupo.values()), default=0)
    for rodada in range(maximo):
        for grupo in sorted(por_grupo):
            lista = por_grupo[grupo]
            if rodada < len(lista):
                registro = lista[rodada]
                ata_id = registro["numeroControlePNCPAta"]
                if ata_id not in ids:
                    escolhidas.append(registro)
                    ids.add(ata_id)
                    if limite is not None and len(escolhidas) >= limite:
                        return escolhidas
    return escolhidas


def decompor(ata_id: str) -> dict[str, Any]:
    m = PADRAO_ATA.fullmatch(ata_id)
    if not m:
        raise ValueError(f"Número de controle fora do padrão esperado: {ata_id}")
    return {
        "cnpj": m.group("cnpj"),
        "sequencialCompra": int(m.group("compra")),
        "anoCompra": int(m.group("ano")),
        "sequencialAta": int(m.group("ata")),
    }


def requisitar(sessao: requests.Session, url: str) -> tuple[dict[str, Any], int]:
    resposta = None
    for tentativa in range(1, 4):
        try:
            resposta = sessao.get(
                url,
                headers={"Accept": "application/json", "User-Agent": "PesquisaAtasPNCP/1.0"},
                timeout=TIMEOUT,
            )
            if resposta.status_code not in (429, 500, 502, 503, 504):
                break
            if tentativa < 3:
                time.sleep(2 ** tentativa)
        except requests.RequestException:
            if tentativa == 3:
                raise
            time.sleep(2 ** tentativa)
    if resposta is None:
        raise requests.ConnectionError("PNCP não respondeu após três tentativas.")
    if resposta.status_code == 204:
        return {}, 204
    resposta.raise_for_status()
    if "json" not in resposta.headers.get("Content-Type", "").lower():
        raise ValueError("PNCP retornou conteúdo que não é JSON.")
    payload = resposta.json()
    if not isinstance(payload, dict):
        raise ValueError("Formato inesperado no detalhe da ata.")
    return payload, resposta.status_code


def data_iso(valor: Any) -> date | None:
    if not valor:
        return None
    try:
        return date.fromisoformat(str(valor)[:10])
    except ValueError:
        return None


def consultar_ata(sessao: requests.Session, registro: dict[str, Any]) -> dict[str, Any]:
    ata_id = registro["numeroControlePNCPAta"]
    chave = decompor(ata_id)
    url = (
        f"{BASE}/v1/orgaos/{chave['cnpj']}/compras/"
        f"{chave['anoCompra']}/{chave['sequencialCompra']}/atas/{chave['sequencialAta']}"
    )
    detalhe, status = requisitar(sessao, url)
    hoje = date.today()
    inicio_raw = detalhe.get("dataVigenciaInicio")
    fim_raw = detalhe.get("dataVigenciaFim")
    cancelado = detalhe.get("cancelado")
    cancelamento_raw = detalhe.get("dataCancelamento")
    inicio, fim, cancelamento = map(data_iso, (inicio_raw, fim_raw, cancelamento_raw))

    if cancelado is True or (cancelamento and cancelamento <= hoje):
        validade = "Não válida"
    elif inicio and fim:
        validade = "Válida" if inicio <= hoje <= fim else "Não válida"
    else:
        validade = "Não foi possível confirmar"

    adesao_raw = detalhe.get("possibilidadeAdesao")
    if adesao_raw is True:
        adesao = "Sim"
    elif adesao_raw is False:
        adesao = "Não"
    else:
        adesao = "Não informado"

    # Não inventar quantitativo: só transportar campos explicitamente presentes.
    quantidade = None
    for campo in ("quantidadeRegistrada", "quantidadeTotal", "quantidade"):
        if detalhe.get(campo) is not None:
            quantidade = detalhe[campo]
            break

    original = registro.get("registroOriginal") or {}
    return {
        "numeroControlePNCPAta": ata_id,
        "numeroControlePNCPCompra": original.get("numeroControlePNCPCompra"),
        "numeroAtaRegistroPreco": detalhe.get("numeroAtaRegistroPreco"),
        "orgao": original.get("nomeOrgao") or detalhe.get("orgaoCompra"),
        "grupos": [g.get("nome") for g in registro.get("gruposIdentificados", [])],
        "objeto": registro.get("objetoContratacao") or detalhe.get("objetoCompra"),
        "possibilidadeAdesao": adesao,
        "possibilidadeAdesaoPNCP": adesao_raw,
        "validade": validade,
        "dataVigenciaInicio": inicio_raw,
        "dataVigenciaFim": fim_raw,
        "quantidadeRegistrada": quantidade,
        "dataConsulta": datetime.now().astimezone().isoformat(timespec="seconds"),
        "statusHTTP": status,
    }


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Consulta em lote: possibilidade de adesão e validade de atas PNCP."
    )
    parser.add_argument("--limite", type=int, default=0, help="Limita a quantidade de atas; padrão 0 consulta todas as atas distintas.")
    parser.add_argument("--pausa", type=float, default=0.7, help="Pausa entre consultas.")
    parser.add_argument("--substituir", action="store_true", help="Substitui as saídas existentes.")
    args = parser.parse_args()
    if args.limite < 0 or args.pausa < 0:
        raise ValueError("--limite não pode ser negativo e --pausa não pode ser negativa.")
    if not args.substituir and (SAIDA_JSON.exists() or SAIDA_CSV.exists()):
        raise FileExistsError("Saídas já existem. Use --substituir para refazer.")

    amostra = selecionar(carregar(), args.limite or None)
    if not amostra:
        raise ValueError("Nenhuma ata válida encontrada em dados/atas_interesse.json.")

    resultados: list[dict[str, Any]] = []
    erros: list[dict[str, str]] = []
    with requests.Session() as sessao:
        for i, registro in enumerate(amostra, 1):
            try:
                item = consultar_ata(sessao, registro)
                resultados.append(item)
                print(
                    f"{i}/{len(amostra)} — {item['numeroControlePNCPAta']} — "
                    f"Adesão: {item['possibilidadeAdesao']} — Validade: {item['validade']}"
                )
            except (requests.RequestException, ValueError, KeyError, TypeError) as exc:
                erros.append({
                    "numeroControlePNCPAta": str(registro.get("numeroControlePNCPAta")),
                    "erro": f"{type(exc).__name__}: {exc}",
                })
                print(f"{i}/{len(amostra)} — ERRO — {exc}")
            if i < len(amostra):
                time.sleep(args.pausa)

    documento = {
        "metadados": {
            "geradoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "fonte": "API oficial PNCP — detalhe individual da ata",
            "atasSelecionadas": len(amostra),
            "modo": "todas as atas distintas" if args.limite == 0 else f"limite de {args.limite} atas",
            "consultasComSucesso": len(resultados),
            "consultasComErro": len(erros),
            "criterios": ["possibilidade de adesão", "validade na data da consulta"],
            "quantitativo": "Exibido somente se explicitamente retornado no detalhe; sem cálculo de saldo.",
            "naoConsultaContratosEmpenhosDocumentos": True,
            "naoAlteraDadosOriginais": True,
        },
        "resultados": resultados,
        "erros": erros,
    }
    SAIDA_JSON.parent.mkdir(parents=True, exist_ok=True)
    SAIDA_JSON.write_text(
        json.dumps(documento, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    campos = [
        "numeroControlePNCPAta", "numeroControlePNCPCompra", "numeroAtaRegistroPreco",
        "orgao", "grupos", "objeto", "possibilidadeAdesao", "validade",
        "dataVigenciaInicio", "dataVigenciaFim", "quantidadeRegistrada", "dataConsulta",
    ]
    with SAIDA_CSV.open("w", encoding="utf-8-sig", newline="") as arquivo:
        escritor = csv.DictWriter(arquivo, fieldnames=campos, delimiter=";")
        escritor.writeheader()
        for item in resultados:
            linha = {campo: item.get(campo) for campo in campos}
            linha["grupos"] = " | ".join(str(x) for x in item.get("grupos", []))
            escritor.writerow(linha)

    print("\nCONSULTA EM LOTE CONCLUÍDA")
    print(f"Atas distintas selecionadas: {len(amostra)}")
    print(f"Consultas concluídas: {len(resultados)}")
    print(f"Erros: {len(erros)}")
    print(f"Adesão permitida: {sum(x['possibilidadeAdesao'] == 'Sim' for x in resultados)}")
    print(f"Atas válidas: {sum(x['validade'] == 'Válida' for x in resultados)}")
    print(f"JSON: {SAIDA_JSON}")
    print(f"CSV: {SAIDA_CSV}")
    print("Nenhum dado original foi alterado.")
    return 0 if resultados else 1


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, json.JSONDecodeError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
