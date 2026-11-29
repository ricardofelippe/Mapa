"""Coleta incremental e retomável dos itens das contratações PNCP."""
from __future__ import annotations
import argparse
import json
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any

import requests

ROOT = Path(__file__).resolve().parents[1]
ENTRADA = ROOT / "dados" / "atas_classificacao.json"
SAIDA = ROOT / "dados" / "itens_contratacoes_completo.json"
BASE = "https://pncp.gov.br/api/pncp"
TIMEOUT = (15, 60)
PADRAO = re.compile(r"^(?P<cnpj>\d{14})-1-(?P<sequencial>\d{1,6})/(?P<ano>\d{4})$")

def carregar_compras() -> list[dict[str, Any]]:
    doc = json.loads(ENTRADA.read_text(encoding="utf-8"))
    registros = doc.get("registros") if isinstance(doc, dict) else None
    if not isinstance(registros, list):
        raise ValueError("Formato inválido em atas_classificacao.json: esperada lista 'registros'.")
    compras: dict[str, dict[str, Any]] = {}
    sem_chave = 0
    for ata in registros:
        if not isinstance(ata, dict):
            continue
        chave = ata.get("numeroControlePNCPCompra")
        if not isinstance(chave, str) or not chave.strip():
            ata_id = ata.get("numeroControlePNCPAta", "")
            chave = ata_id.rsplit("-", 1)[0] if isinstance(ata_id, str) else ""
        m = PADRAO.fullmatch(chave.strip()) if isinstance(chave, str) else None
        if not m:
            sem_chave += 1
            continue
        compras.setdefault(m.group(0), {
            "numeroControlePNCPCompra": m.group(0),
            "cnpj": m.group("cnpj"),
            "ano": int(m.group("ano")),
            "sequencial": int(m.group("sequencial")),
        })
    print(f"Atas na base: {len(registros)}")
    print(f"Contratações únicas: {len(compras)}")
    print(f"Atas sem identificador válido: {sem_chave}")
    return list(compras.values())

def requisitar(compra: dict[str, Any], sessao: requests.Session) -> tuple[list[dict[str, Any]], int]:
    url = (f"{BASE}/v1/orgaos/{compra['cnpj']}/compras/"
           f"{compra['ano']}/{compra['sequencial']}/itens")
    pagina, itens_total, paginas = 1, [], 0
    while True:
        resposta = None
        for tentativa in range(1, 4):
            try:
                resposta = sessao.get(
                    url, params={"pagina": pagina, "tamanhoPagina": 100},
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
            raise requests.ConnectionError("Sem resposta do PNCP após três tentativas.")
        if resposta.status_code == 204:
            break
        resposta.raise_for_status()
        if "json" not in resposta.headers.get("Content-Type", "").lower():
            raise ValueError("PNCP retornou conteúdo que não é JSON.")
        payload = resposta.json()
        if isinstance(payload, dict):
            itens = payload.get("itens")
            if itens is None and isinstance(payload.get("data"), list):
                itens = payload["data"]
            if itens is None and isinstance(payload.get("data"), dict):
                itens = payload["data"].get("itens")
            total_paginas = payload.get("totalPaginas")
        elif isinstance(payload, list):
            itens, total_paginas = payload, None
        else:
            raise ValueError("Formato inesperado na resposta do PNCP.")
        if not isinstance(itens, list):
            raise ValueError("Resposta não contém lista de itens reconhecível.")
        itens_total.extend(x for x in itens if isinstance(x, dict))
        paginas += 1
        if total_paginas is not None:
            if pagina >= int(total_paginas):
                break
        elif len(itens) < 100:
            break
        pagina += 1
    return itens_total, paginas

def salvar(doc: dict[str, Any]) -> None:
    doc["metadados"]["atualizadoEm"] = datetime.now().astimezone().isoformat(timespec="seconds")
    doc["metadados"]["contratacoesComSucesso"] = len(doc["contratacoes"])
    doc["metadados"]["contratacoesComErro"] = len(doc["erros"])
    doc["metadados"]["itensObtidos"] = sum(x["quantidadeItens"] for x in doc["contratacoes"])
    temporario = SAIDA.with_suffix(".tmp")
    temporario.write_text(json.dumps(doc, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    temporario.replace(SAIDA)

def main() -> int:
    parser = argparse.ArgumentParser(description="Coleta todos os itens PNCP com salvamento incremental e retomada automática.")
    parser.add_argument("--limite", type=int, default=0, help="Limita contratações para teste; 0 significa todas (padrão).")
    parser.add_argument("--pausa", type=float, default=1.0, help="Intervalo entre contratações (padrão: 1 segundo).")
    args = parser.parse_args()
    if not ENTRADA.exists():
        raise FileNotFoundError(f"Base não encontrada: {ENTRADA}")
    if args.limite < 0 or args.pausa < 0:
        raise ValueError("--limite e --pausa não podem ser negativos.")
    compras = carregar_compras()
    if args.limite:
        compras = compras[:args.limite]
    if SAIDA.exists():
        doc = json.loads(SAIDA.read_text(encoding="utf-8"))
        if not isinstance(doc, dict) or not isinstance(doc.get("contratacoes"), list) or not isinstance(doc.get("erros"), list):
            raise ValueError("Arquivo de progresso existente tem estrutura inesperada; preservado sem alteração.")
        print(f"Retomando arquivo existente: {len(doc['contratacoes'])} sucessos já salvos.")
    else:
        doc = {
            "metadados": {"versao": 1, "fonte": "API PNCP — itens da contratação",
                          "endpoint": "/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{sequencial}/itens"},
            "contratacoes": [], "erros": []
        }
    concluidas = {x.get("numeroControlePNCPCompra") for x in doc["contratacoes"]}
    erros_antigos = {x.get("numeroControlePNCPCompra"): x for x in doc["erros"]}
    fila = [x for x in compras if x["numeroControlePNCPCompra"] not in concluidas]
    print(f"Contratações nesta execução: {len(fila)}")
    if not fila:
        print("Não há novas contratações para consultar.")
        return 0
    falhas_novas = []
    with requests.Session() as sessao:
        for i, compra in enumerate(fila, 1):
            chave = compra["numeroControlePNCPCompra"]
            try:
                itens, paginas = requisitar(compra, sessao)
                doc["contratacoes"].append({
                    **compra, "paginas": paginas, "quantidadeItens": len(itens),
                    "itens": itens, "statusConsulta": "sucesso"
                })
                erros_antigos.pop(chave, None)
                print(f"{i}/{len(fila)} — OK — {chave}: {len(itens)} itens")
            except (requests.RequestException, ValueError, KeyError, TypeError) as exc:
                erro = {"numeroControlePNCPCompra": chave, "erro": f"{type(exc).__name__}: {exc}"}
                erros_antigos[chave] = erro
                falhas_novas.append(erro)
                print(f"{i}/{len(fila)} — ERRO — {chave}: {exc}")
            doc["erros"] = list(erros_antigos.values())
            salvar(doc)
            if i < len(fila):
                time.sleep(args.pausa)
    print("\nCOLETA CONCLUÍDA NESTA EXECUÇÃO")
    print(f"Contratações com sucesso acumuladas: {len(doc['contratacoes'])}")
    print(f"Contratações com erro pendentes: {len(doc['erros'])}")
    print(f"Itens obtidos acumulados: {doc['metadados']['itensObtidos']}")
    print(f"Arquivo: {SAIDA}")
    print("Nenhuma classificação foi aplicada.")
    return 0 if not falhas_novas else 2

if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, json.JSONDecodeError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
