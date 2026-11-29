"""Consulta itens das contratações vinculadas às atas do conjunto local.

Faz piloto limitado por padrão. Não altera a base de atas nem aplica classificações.
"""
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
SAIDA = ROOT / "dados" / "itens_contratacoes_amostra.json"
BASE = "https://pncp.gov.br/api/consulta"
TIMEOUT = (15, 60)
INTERVALO = 1.0
PADRAO = re.compile(r"^(?P<cnpj>\d{14})-1-(?P<sequencial>\d{1,6})/(?P<ano>\d{4})$")

def carregar_compras() -> list[dict[str, Any]]:
    if not ENTRADA.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {ENTRADA}")
    doc = json.loads(ENTRADA.read_text(encoding="utf-8"))
    registros = doc.get("registros") if isinstance(doc, dict) else None
    if not isinstance(registros, list):
        raise ValueError("Formato inválido: esperado objeto com lista 'registros'.")
    compras: dict[str, dict[str, Any]] = {}
    sem_chave = 0
    for ata in registros:
        if not isinstance(ata, dict):
            continue
        chave = ata.get("numeroControlePNCPCompra")
        if not isinstance(chave, str) or not chave.strip():
            ata_id = ata.get("numeroControlePNCPAta", "")
            if isinstance(ata_id, str):
                chave = ata_id.rsplit("-", 1)[0]
        match = PADRAO.fullmatch(chave.strip()) if isinstance(chave, str) else None
        if not match:
            sem_chave += 1
            continue
        compra_id = match.group(0)
        compras.setdefault(compra_id, {
            "numeroControlePNCPCompra": compra_id,
            "cnpj": match.group("cnpj"),
            "ano": int(match.group("ano")),
            "sequencial": int(match.group("sequencial")),
            "numeroControlePNCPAtaExemplo": ata.get("numeroControlePNCPAta"),
            "objetoContratacao": ata.get("objetoContratacao"),
        })
    resultado = list(compras.values())
    print(f"Atas na base: {len(registros)}")
    print(f"Contratações únicas identificadas: {len(resultado)}")
    print(f"Atas sem identificador de contratação válido: {sem_chave}")
    return resultado

def requisitar_itens(compra: dict[str, Any], sessao: requests.Session) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    url = (f"{BASE}/v1/orgaos/{compra['cnpj']}/compras/"
           f"{compra['ano']}/{compra['sequencial']}/itens")
    pagina = 1
    todos: list[dict[str, Any]] = []
    paginas = 0
    while True:
        resposta = None
        for tentativa in range(1, 4):
            try:
                resposta = sessao.get(
                    url,
                    params={"pagina": pagina, "tamanhoPagina": 100},
                    headers={
                        "Accept": "application/json",
                        "User-Agent": "PesquisaAtasPNCP/1.0",
                    },
                    timeout=TIMEOUT,
                )
                if resposta.status_code not in (429, 500, 502, 503, 504):
                    break
                if tentativa < 3:
                    time.sleep(2 ** tentativa)
            except requests.ConnectionError:
                if tentativa == 3:
                    raise
                time.sleep(2 ** tentativa)
        if resposta is None:
            raise requests.ConnectionError("Não foi possível estabelecer conexão com o PNCP.")
        if resposta.status_code == 204:
            break
        resposta.raise_for_status()
        if "json" not in resposta.headers.get("Content-Type", "").lower():
            raise ValueError(f"Resposta não JSON para {compra['numeroControlePNCPCompra']}")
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
            raise ValueError(f"Formato inesperado para {compra['numeroControlePNCPCompra']}")
        if not isinstance(itens, list):
            raise ValueError(f"Lista de itens ausente na resposta de {compra['numeroControlePNCPCompra']}")
        todos.extend(x for x in itens if isinstance(x, dict))
        paginas += 1
        if total_paginas is not None:
            if pagina >= int(total_paginas):
                break
        elif len(itens) < 100:
            break
        pagina += 1
    return todos, {"paginas": paginas, "quantidadeItens": len(todos)}

def main() -> int:
    parser = argparse.ArgumentParser(description="Consulta itens PNCP para uma amostra de contratações vinculadas às atas.")
    parser.add_argument("--limite", type=int, default=5, help="Número máximo de contratações únicas no teste (padrão: 5).")
    parser.add_argument("--pausa", type=float, default=INTERVALO, help="Pausa entre contratações, em segundos.")
    parser.add_argument("--substituir", action="store_true", help="Permite substituir a saída anterior do piloto.")
    args = parser.parse_args()
    if args.limite < 1:
        raise ValueError("--limite deve ser maior que zero.")
    if args.pausa < 0:
        raise ValueError("--pausa não pode ser negativa.")
    if SAIDA.exists() and not args.substituir:
        raise FileExistsError(f"{SAIDA.name} já existe. Use --substituir para gerar novamente.")
    compras = carregar_compras()
    if not compras:
        raise ValueError("Nenhuma contratação pôde ser identificada a partir dos números de controle.")
    amostra = compras[:args.limite]
    resultados, erros = [], []
    with requests.Session() as sessao:
        for i, compra in enumerate(amostra, 1):
            try:
                itens, auditoria = requisitar_itens(compra, sessao)
                resultados.append({
                    **compra,
                    **auditoria,
                    "itens": itens,
                    "statusConsulta": "sucesso",
                })
                print(f"{i}/{len(amostra)} — {compra['numeroControlePNCPCompra']}: {len(itens)} itens")
            except (requests.RequestException, ValueError, KeyError, TypeError) as exc:
                erros.append({"numeroControlePNCPCompra": compra["numeroControlePNCPCompra"], "erro": f"{type(exc).__name__}: {exc}"})
                print(f"{i}/{len(amostra)} — ERRO: {compra['numeroControlePNCPCompra']} — {exc}")
            if i < len(amostra):
                time.sleep(args.pausa)
    documento = {
        "metadados": {
            "versao": 1,
            "geradoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "fonte": "API Consulta PNCP — itens da contratação",
            "endpoint": "/v1/orgaos/{cnpj}/compras/{ano}/{sequencial}/itens",
            "contratacoesSelecionadas": len(amostra),
            "contratacoesConsultadasComSucesso": len(resultados),
            "contratacoesComErro": len(erros),
            "quantidadeItensObtidos": sum(x["quantidadeItens"] for x in resultados),
            "limiteAplicado": args.limite,
        },
        "contratacoes": resultados,
        "erros": erros,
    }
    SAIDA.parent.mkdir(parents=True, exist_ok=True)
    SAIDA.write_text(json.dumps(documento, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print("\nPILOTO CONCLUÍDO")
    print(f"Contratações consultadas: {len(resultados)}")
    print(f"Itens obtidos: {documento['metadados']['quantidadeItensObtidos']}")
    print(f"Erros: {len(erros)}")
    print(f"Arquivo: {SAIDA}")
    print("Nenhuma classificação foi aplicada às atas.")
    return 0 if resultados else 1

if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, json.JSONDecodeError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
