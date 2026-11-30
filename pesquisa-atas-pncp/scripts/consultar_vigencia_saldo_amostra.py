"""Piloto de consulta de vigência, contratos vinculados e documentos das atas.

Entrada local: dados/atas_interesse.json
Saída local:
  dados/diagnostico_vigencia_saldo_amostra.json
  dados/diagnostico_vigencia_saldo_amostra.csv

Consulta somente endpoints GET do PNCP. Não altera dados originais.
O PNCP informa vigência da ata e contratos/empenhos vinculados, mas esses
endpoints não garantem, por si, saldo atualizado por item. O piloto registra
essa limitação sem estimar saldo.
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


def selecionar(resultados: list[dict[str, Any]], limite: int) -> list[dict[str, Any]]:
    """Seleciona atas distintas, priorizando diversidade entre os grupos."""
    por_grupo: dict[str, list[dict[str, Any]]] = {}
    vistos_por_grupo: dict[str, set[str]] = {}
    for registro in resultados:
        ata_id = registro.get("numeroControlePNCPAta")
        if not isinstance(ata_id, str):
            continue
        for grupo in registro.get("gruposIdentificados") or []:
            nome = str(grupo.get("nome") or grupo.get("id") or "Sem grupo")
            por_grupo.setdefault(nome, [])
            vistos_por_grupo.setdefault(nome, set())
            if ata_id not in vistos_por_grupo[nome]:
                por_grupo[nome].append(registro)
                vistos_por_grupo[nome].add(ata_id)

    escolhidas: list[dict[str, Any]] = []
    ids: set[str] = set()
    # Duas atas por grupo em rodadas, evitando que um grupo domine a amostra.
    max_por_grupo = max((len(x) for x in por_grupo.values()), default=0)
    for rodada in range(max_por_grupo):
        for nome in sorted(por_grupo):
            lista = por_grupo[nome]
            if rodada < len(lista):
                item = lista[rodada]
                ata_id = item.get("numeroControlePNCPAta")
                if ata_id not in ids:
                    escolhidas.append(item)
                    ids.add(ata_id)
                    if len(escolhidas) >= limite:
                        return escolhidas
    return escolhidas


def decompor(ata_id: str) -> dict[str, Any]:
    m = PADRAO_ATA.fullmatch(ata_id)
    if not m:
        raise ValueError(f"Número de controle da ata fora do padrão esperado: {ata_id}")
    return {
        "cnpj": m.group("cnpj"),
        "sequencialCompra": int(m.group("compra")),
        "anoCompra": int(m.group("ano")),
        "sequencialAta": int(m.group("ata")),
    }


def requisitar_json(sessao: requests.Session, url: str, params: dict[str, Any] | None = None) -> tuple[Any, int]:
    resposta = None
    for tentativa in range(1, 4):
        try:
            resposta = sessao.get(
                url, params=params,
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
        return None, 204
    resposta.raise_for_status()
    if "json" not in resposta.headers.get("Content-Type", "").lower():
        raise ValueError(f"Resposta não JSON: {url}")
    return resposta.json(), resposta.status_code


def extrair_lista(payload: Any, chaves: tuple[str, ...]) -> tuple[list[dict[str, Any]], int | None]:
    if payload is None:
        return [], 0
    if isinstance(payload, list):
        return [x for x in payload if isinstance(x, dict)], None
    if not isinstance(payload, dict):
        raise ValueError("Formato inesperado na resposta paginada.")
    lista = None
    for chave in chaves:
        if isinstance(payload.get(chave), list):
            lista = payload[chave]
            break
    if lista is None and isinstance(payload.get("data"), list):
        lista = payload["data"]
    if lista is None and isinstance(payload.get("data"), dict):
        for chave in chaves:
            if isinstance(payload["data"].get(chave), list):
                lista = payload["data"][chave]
                break
    if lista is None:
        # Alguns endpoints devolvem objeto único; não o confundir com lista.
        return [], int(payload.get("totalPaginas", 0) or 0)
    total = payload.get("totalPaginas")
    return [x for x in lista if isinstance(x, dict)], int(total) if total is not None else None


def consultar_paginado(sessao: requests.Session, url: str, chaves: tuple[str, ...]) -> list[dict[str, Any]]:
    todos: list[dict[str, Any]] = []
    pagina = 1
    while True:
        payload, status = requisitar_json(
            sessao, url, {"pagina": pagina, "tamanhoPagina": 100}
        )
        if status == 204:
            break
        itens, total_paginas = extrair_lista(payload, chaves)
        todos.extend(itens)
        if total_paginas is not None:
            if total_paginas == 0 or pagina >= total_paginas:
                break
        elif len(itens) < 100:
            break
        pagina += 1
    return todos


def consultar_ata(sessao: requests.Session, chave: dict[str, Any]) -> dict[str, Any]:
    base = (
        f"{BASE}/v1/orgaos/{chave['cnpj']}/compras/"
        f"{chave['anoCompra']}/{chave['sequencialCompra']}/atas/{chave['sequencialAta']}"
    )
    detalhe, status_detalhe = requisitar_json(sessao, base)
    contratos = consultar_paginado(sessao, base + "/contratos", ("data", "contratos"))
    documentos = consultar_paginado(sessao, base + "/arquivos", ("data", "arquivos", "documentos"))

    if not isinstance(detalhe, dict):
        detalhe = {}
    hoje = date.today()
    inicio = detalhe.get("dataVigenciaInicio") or detalhe.get("vigenciaInicio")
    fim = detalhe.get("dataVigenciaFim") or detalhe.get("vigenciaFim")
    cancelado = detalhe.get("cancelado")
    cancelamento = detalhe.get("dataCancelamento")
    situacao = "não confirmada"
    try:
        data_inicio = date.fromisoformat(inicio) if inicio else None
        data_fim = date.fromisoformat(fim) if fim else None
        data_cancelamento = date.fromisoformat(str(cancelamento)[:10]) if cancelamento else None
        if cancelado is True or (data_cancelamento and data_cancelamento <= hoje):
            situacao = "cancelada"
        elif data_inicio and data_fim and data_inicio <= hoje <= data_fim:
            situacao = "vigente"
        elif data_fim and hoje > data_fim:
            situacao = "vencida"
        elif data_inicio and hoje < data_inicio:
            situacao = "ainda não iniciada"
    except ValueError:
        situacao = "datas inválidas ou incompletas"

    return {
        "consultaHttp": status_detalhe,
        "numeroAtaRegistroPreco": detalhe.get("numeroAtaRegistroPreco"),
        "dataVigenciaInicio": inicio,
        "dataVigenciaFim": fim,
        "cancelado": cancelado,
        "dataCancelamento": cancelamento,
        "situacaoCalculadaNaConsulta": situacao,
        "dataConsulta": datetime.now().astimezone().isoformat(timespec="seconds"),
        "possibilidadeAdesao": detalhe.get("possibilidadeAdesao"),
        "dataAtualizacao": detalhe.get("dataAtualizacao"),
        "dataAtualizacaoGlobal": detalhe.get("dataAtualizacaoGlobal"),
        "quantidadeContratosEmpenhosVinculados": len(contratos),
        "quantidadeAdesoesIdentificadas": sum(1 for x in contratos if x.get("frutoAdesao") is True),
        "contratosEmpenhos": contratos,
        "documentos": documentos,
        "saldoDisponivelPorItem": None,
        "situacaoSaldo": "não confirmado: endpoints consultados não fornecem saldo atualizado por item",
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Piloto PNCP de vigência, contratos vinculados e documentos de atas.")
    parser.add_argument("--limite", type=int, default=12, help="Número de atas distintas no piloto (padrão: 12).")
    parser.add_argument("--pausa", type=float, default=0.7, help="Pausa entre atas (padrão: 0,7 segundo).")
    parser.add_argument("--substituir", action="store_true", help="Substitui os arquivos de saída do piloto.")
    args = parser.parse_args()
    if args.limite < 1 or args.pausa < 0:
        raise ValueError("--limite deve ser maior que zero e --pausa não pode ser negativa.")
    if not args.substituir and (SAIDA_JSON.exists() or SAIDA_CSV.exists()):
        raise FileExistsError("Saída do piloto já existe. Use --substituir para refazer.")
    resultados = carregar()
    amostra = selecionar(resultados, args.limite)
    if not amostra:
        raise ValueError("Nenhuma ata válida foi encontrada em atas_interesse.json.")

    saidas: list[dict[str, Any]] = []
    erros: list[dict[str, str]] = []
    with requests.Session() as sessao:
        for i, registro in enumerate(amostra, 1):
            ata_id = registro["numeroControlePNCPAta"]
            try:
                chave = decompor(ata_id)
                consulta = consultar_ata(sessao, chave)
                saidas.append({
                    "numeroControlePNCPAta": ata_id,
                    "numeroControlePNCPCompra": (registro.get("registroOriginal") or {}).get("numeroControlePNCPCompra"),
                    "grupos": [x.get("nome") for x in registro.get("gruposIdentificados", [])],
                    "objetoContratacao": registro.get("objetoContratacao"),
                    "orgao": (registro.get("registroOriginal") or {}).get("nomeOrgao"),
                    **consulta,
                })
                print(
                    f"{i}/{len(amostra)} — {ata_id} — {consulta['situacaoCalculadaNaConsulta']} — "
                    f"contratos/empenhos: {consulta['quantidadeContratosEmpenhosVinculados']} — "
                    f"documentos: {len(consulta['documentos'])}"
                )
            except (requests.RequestException, ValueError, KeyError, TypeError) as exc:
                erros.append({"numeroControlePNCPAta": ata_id, "erro": f"{type(exc).__name__}: {exc}"})
                print(f"{i}/{len(amostra)} — ERRO — {ata_id}: {exc}")
            if i < len(amostra):
                time.sleep(args.pausa)

    documento = {
        "metadados": {
            "versao": 1,
            "geradoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "fonte": "API Consulta PNCP — detalhe da ata, contratos/empenhos vinculados e documentos",
            "endpoints": [
                "/v1/orgaos/{cnpj}/compras/{anoCompra}/{sequencialCompra}/atas/{sequencialAta}",
                "/v1/orgaos/{cnpj}/compras/{ano}/{sequencial}/atas/{sequencialAta}/contratos",
                "/v1/orgaos/{cnpj}/compras/{anoCompra}/{sequencialCompra}/atas/{sequencialAta}/arquivos",
            ],
            "atasSelecionadas": len(amostra),
            "consultasComSucesso": len(saidas),
            "consultasComErro": len(erros),
            "saldo": "Não calculado. A consulta de contratos/empenhos não comprova, isoladamente, consumo integral nem saldo remanescente por item.",
            "naoAlteraDadosOriginais": True,
        },
        "resultados": saidas,
        "erros": erros,
    }
    SAIDA_JSON.parent.mkdir(parents=True, exist_ok=True)
    SAIDA_JSON.write_text(json.dumps(documento, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    with SAIDA_CSV.open("w", encoding="utf-8-sig", newline="") as arquivo:
        campos = [
            "numeroControlePNCPAta", "numeroControlePNCPCompra", "grupos", "orgao",
            "situacaoCalculadaNaConsulta", "dataVigenciaInicio", "dataVigenciaFim",
            "cancelado", "dataCancelamento", "possibilidadeAdesao",
            "quantidadeContratosEmpenhosVinculados", "quantidadeAdesoesIdentificadas",
            "quantidadeDocumentos", "situacaoSaldo",
        ]
        escritor = csv.DictWriter(arquivo, fieldnames=campos, delimiter=";")
        escritor.writeheader()
        for item in saidas:
            linha = {k: item.get(k) for k in campos if k != "quantidadeDocumentos"}
            linha["grupos"] = " | ".join(str(x) for x in item.get("grupos", []))
            linha["quantidadeDocumentos"] = len(item.get("documentos", []))
            escritor.writerow(linha)

    print("\nPILOTO DE VIGÊNCIA E SALDO CONCLUÍDO")
    print(f"Atas selecionadas: {len(amostra)}")
    print(f"Consultas concluídas: {len(saidas)}")
    print(f"Erros: {len(erros)}")
    print(f"Com vigência calculável: {sum(1 for x in saidas if x['situacaoCalculadaNaConsulta'] in ('vigente','vencida','cancelada','ainda não iniciada'))}")
    print(f"Saldo confirmado: 0 (não é fornecido diretamente pelos endpoints consultados)")
    print(f"JSON: {SAIDA_JSON}")
    print(f"CSV:  {SAIDA_CSV}")
    print("Nenhum dado original foi alterado.")
    return 0 if saidas else 1


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, json.JSONDecodeError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
