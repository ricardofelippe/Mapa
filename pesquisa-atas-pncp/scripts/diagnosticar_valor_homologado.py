"""Diagnóstico isolado dos resultados homologados de itens no PNCP.

Lê a base local de atas, seleciona até cinco contratações distintas e consulta
os resultados dos itens no PNCP. Não calcula totais, não altera dados existentes
e não integra o pipeline principal.

Execução, na pasta pesquisa-atas-pncp:
    python scripts/diagnosticar_valor_homologado.py

Saídas:
    diagnostico_valor_homologado/diagnostico_valor_homologado.json
    diagnostico_valor_homologado/diagnostico_valor_homologado.csv
"""
from __future__ import annotations

import argparse
import csv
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
PASTA_SAIDA = ROOT / "diagnostico_valor_homologado"
SAIDA_JSON = PASTA_SAIDA / "diagnostico_valor_homologado.json"
SAIDA_CSV = PASTA_SAIDA / "diagnostico_valor_homologado.csv"

BASE = "https://pncp.gov.br/api/pncp"
TIMEOUT = (15, 60)
INTERVALO = 0.5
PADRAO = re.compile(
    r"^(?P<cnpj>\\d{14})-1-(?P<sequencial>\\d{1,6})/(?P<ano>\\d{4})$"
)


def carregar_contratacoes() -> list[dict[str, Any]]:
    if not ENTRADA.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {ENTRADA}")

    documento = json.loads(ENTRADA.read_text(encoding="utf-8"))
    registros = documento.get("registros") if isinstance(documento, dict) else None
    if not isinstance(registros, list):
        raise ValueError("Formato inválido: esperado objeto com lista 'registros'.")

    compras: dict[str, dict[str, Any]] = {}
    for ata in registros:
        if not isinstance(ata, dict):
            continue

        chave = ata.get("numeroControlePNCPCompra")
        if not isinstance(chave, str) or not chave.strip():
            controle_ata = ata.get("numeroControlePNCPAta", "")
            chave = controle_ata.rsplit("-", 1)[0] if isinstance(controle_ata, str) else ""

        match = PADRAO.fullmatch(chave.strip()) if isinstance(chave, str) else None
        if not match:
            continue

        compra_id = match.group(0)
        if compra_id not in compras:
            compras[compra_id] = {
                "numeroControlePNCPCompra": compra_id,
                "cnpj": match.group("cnpj"),
                "ano": int(match.group("ano")),
                "sequencial": int(match.group("sequencial")),
                "atas": [],
            }

        resumo_ata = {
            "numeroControlePNCPAta": ata.get("numeroControlePNCPAta"),
            "numeroAtaRegistroPreco": ata.get("numeroAtaRegistroPreco"),
            "anoAta": ata.get("anoAta"),
            "objetoContratacao": ata.get("objetoContratacao"),
            "nomeUnidadeGerenciadora": ata.get("nomeUnidadeGerenciadora"),
        }
        if resumo_ata not in compras[compra_id]["atas"]:
            compras[compra_id]["atas"].append(resumo_ata)

    return list(compras.values())


def requisitar_json(sessao: requests.Session, url: str, params: dict[str, Any] | None = None) -> Any:
    resposta = None
    for tentativa in range(1, 4):
        try:
            resposta = sessao.get(
                url,
                params=params,
                headers={
                    "Accept": "application/json",
                    "User-Agent": "PesquisaAtasPNCP/1.0 (diagnostico)",
                },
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
        raise requests.ConnectionError("PNCP não retornou resposta.")
    if resposta.status_code == 204:
        return []
    resposta.raise_for_status()
    if "json" not in resposta.headers.get("Content-Type", "").lower():
        raise ValueError(f"Resposta não JSON: {url}")
    return resposta.json()


def extrair_lista(payload: Any, chaves: tuple[str, ...]) -> list[dict[str, Any]]:
    if isinstance(payload, list):
        return [x for x in payload if isinstance(x, dict)]
    if isinstance(payload, dict):
        for chave in chaves:
            valor = payload.get(chave)
            if isinstance(valor, list):
                return [x for x in valor if isinstance(x, dict)]
        data = payload.get("data")
        if isinstance(data, list):
            return [x for x in data if isinstance(x, dict)]
        if isinstance(data, dict):
            for chave in chaves:
                valor = data.get(chave)
                if isinstance(valor, list):
                    return [x for x in valor if isinstance(x, dict)]
    raise ValueError("A resposta do PNCP não contém uma lista reconhecível.")


def consultar_itens(compra: dict[str, Any], sessao: requests.Session) -> list[dict[str, Any]]:
    url = (
        f"{BASE}/v1/orgaos/{compra['cnpj']}/compras/"
        f"{compra['ano']}/{compra['sequencial']}/itens"
    )
    pagina = 1
    itens: list[dict[str, Any]] = []

    while True:
        payload = requisitar_json(
            sessao, url, {"pagina": pagina, "tamanhoPagina": 100}
        )
        if payload == []:
            break
        pagina_itens = extrair_lista(payload, ("itens",))
        itens.extend(pagina_itens)

        total_paginas = payload.get("totalPaginas") if isinstance(payload, dict) else None
        if total_paginas is None and isinstance(payload, dict) and isinstance(payload.get("data"), dict):
            total_paginas = payload["data"].get("totalPaginas")
        if total_paginas is not None:
            if pagina >= int(total_paginas):
                break
        elif len(pagina_itens) < 100:
            break
        pagina += 1

    return itens


def consultar_resultados(
    compra: dict[str, Any], item: dict[str, Any], sessao: requests.Session
) -> list[dict[str, Any]]:
    numero_item = item.get("numeroItem")
    if numero_item is None:
        numero_item = item.get("numero")
    if numero_item is None:
        raise ValueError("Item sem numeroItem; não foi possível consultar resultados.")

    url = (
        f"{BASE}/v1/orgaos/{compra['cnpj']}/compras/"
        f"{compra['ano']}/{compra['sequencial']}/itens/{numero_item}/resultados"
    )
    payload = requisitar_json(sessao, url)
    if payload == []:
        return []
    return extrair_lista(payload, ("listaResultados", "resultados", "itens"))


def valor_campo(objeto: dict[str, Any], *nomes: str) -> Any:
    for nome in nomes:
        if objeto.get(nome) is not None:
            return objeto.get(nome)
    return None


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Diagnóstico amostral dos resultados homologados de itens no PNCP."
    )
    parser.add_argument("--limite", type=int, default=5,
                        help="Contratações distintas a consultar (padrão: 5).")
    parser.add_argument("--itens-por-compra", type=int, default=15,
                        help="Máximo de itens por contratação (padrão: 15; 0 = todos).")
    parser.add_argument("--pausa", type=float, default=INTERVALO,
                        help="Pausa entre consultas, em segundos.")
    args = parser.parse_args()

    if args.limite < 1 or args.itens_por_compra < 0 or args.pausa < 0:
        raise ValueError("Informe limite >= 1, itens-por-compra >= 0 e pausa >= 0.")
    if SAIDA_JSON.exists() or SAIDA_CSV.exists():
        raise FileExistsError(
            "Já existe relatório de diagnóstico. Renomeie ou mova os arquivos "
            "da pasta diagnostico_valor_homologado antes de executar novamente."
        )

    compras = carregar_contratacoes()
    if not compras:
        raise ValueError("Nenhuma contratação válida foi identificada na base local.")

    amostra = compras[:args.limite]
    contratacoes: list[dict[str, Any]] = []
    linhas_csv: list[dict[str, Any]] = []
    erros: list[dict[str, str]] = []

    print(f"Contratações distintas disponíveis: {len(compras)}")
    print(f"Contratações selecionadas: {len(amostra)}")
    print("Consulta apenas leitura. Nenhum arquivo da base será alterado.")

    with requests.Session() as sessao:
        for indice, compra in enumerate(amostra, 1):
            chave = compra["numeroControlePNCPCompra"]
            registro: dict[str, Any] = {
                **compra,
                "statusConsulta": "iniciada",
                "quantidadeItensEncontrados": 0,
                "quantidadeItensConsultados": 0,
                "consultaParcial": False,
                "itens": [],
            }
            try:
                itens = consultar_itens(compra, sessao)
                registro["quantidadeItensEncontrados"] = len(itens)
                selecionados = itens
                if args.itens_por_compra:
                    selecionados = itens[:args.itens_por_compra]
                registro["consultaParcial"] = len(selecionados) < len(itens)

                for item in selecionados:
                    try:
                        resultados = consultar_resultados(compra, item, sessao)
                        item_info = {
                            "numeroItem": valor_campo(item, "numeroItem", "numero"),
                            "descricao": valor_campo(item, "descricao", "descricaoItem"),
                            "quantidade": valor_campo(item, "quantidade", "quantidadeItem"),
                            "unidadeMedida": valor_campo(item, "unidadeMedida", "unidadeMedidaNome"),
                            "situacaoItem": valor_campo(item, "situacaoCompraItemNome", "situacaoCompraItem"),
                            "resultados": resultados,
                        }
                        registro["itens"].append(item_info)
                        registro["quantidadeItensConsultados"] += 1

                        if not resultados:
                            linhas_csv.append({
                                "numeroControlePNCPCompra": chave,
                                "quantidadeAtasVinculadas": len(compra["atas"]),
                                "numeroControlePNCPAta": " | ".join(
                                    str(a.get("numeroControlePNCPAta") or "") for a in compra["atas"]
                                ),
                                "numeroItem": item_info["numeroItem"],
                                "descricaoItem": item_info["descricao"],
                                "quantidadeItem": item_info["quantidade"],
                                "sequencialResultado": None,
                                "situacaoResultado": None,
                                "situacaoResultadoId": None,
                                "quantidadeHomologada": None,
                                "valorUnitarioHomologado": None,
                                "valorTotalHomologadoRetornado": None,
                                "cnpjFornecedor": None,
                                "nomeFornecedor": None,
                                "ordemClassificacaoSrp": None,
                                "observacao": "Item sem resultado retornado",
                            })

                        for resultado in resultados:
                            linhas_csv.append({
                                "numeroControlePNCPCompra": chave,
                                "quantidadeAtasVinculadas": len(compra["atas"]),
                                "numeroControlePNCPAta": " | ".join(
                                    str(a.get("numeroControlePNCPAta") or "") for a in compra["atas"]
                                ),
                                "numeroItem": item_info["numeroItem"],
                                "descricaoItem": item_info["descricao"],
                                "quantidadeItem": item_info["quantidade"],
                                "sequencialResultado": valor_campo(resultado, "sequencialResultado"),
                                "situacaoResultado": valor_campo(
                                    resultado, "situacaoCompraItemResultadoNome", "situacaoResultadoNome"
                                ),
                                "situacaoResultadoId": valor_campo(
                                    resultado, "situacaoCompraItemResultadoId", "situacaoResultadoId"
                                ),
                                "quantidadeHomologada": valor_campo(resultado, "quantidadeHomologada"),
                                "valorUnitarioHomologado": valor_campo(resultado, "valorUnitarioHomologado"),
                                "valorTotalHomologadoRetornado": valor_campo(resultado, "valorTotalHomologado"),
                                "cnpjFornecedor": valor_campo(resultado, "niFornecedor", "cnpjFornecedor"),
                                "nomeFornecedor": valor_campo(resultado, "nomeRazaoSocialFornecedor", "nomeFornecedor"),
                                "ordemClassificacaoSrp": valor_campo(resultado, "ordemClassificacaoSrp"),
                                "observacao": "",
                            })
                    except (requests.RequestException, ValueError, KeyError, TypeError) as exc:
                        erros.append({
                            "numeroControlePNCPCompra": chave,
                            "numeroItem": str(valor_campo(item, "numeroItem", "numero")),
                            "erro": f"{type(exc).__name__}: {exc}",
                        })
                    time.sleep(args.pausa)

                registro["statusConsulta"] = "sucesso_com_erros" if any(
                    e["numeroControlePNCPCompra"] == chave for e in erros
                ) else "sucesso"
                print(
                    f"{indice}/{len(amostra)} — {chave}: "
                    f"{registro['quantidadeItensConsultados']}/{len(itens)} itens consultados; "
                    f"{len(compra['atas'])} ata(s) vinculada(s)"
                )
            except (requests.RequestException, ValueError, KeyError, TypeError) as exc:
                registro["statusConsulta"] = "erro"
                erros.append({
                    "numeroControlePNCPCompra": chave,
                    "numeroItem": "",
                    "erro": f"{type(exc).__name__}: {exc}",
                })
                print(f"{indice}/{len(amostra)} — ERRO — {chave}: {exc}")

            contratacoes.append(registro)

    PASTA_SAIDA.mkdir(parents=True, exist_ok=True)
    documento = {
        "metadados": {
            "versao": 1,
            "geradoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "fonte": "API oficial do PNCP",
            "objetivo": "Inspecionar resultados por item; nenhum total é calculado neste diagnóstico.",
            "endpointItens": "/v1/orgaos/{cnpj}/compras/{ano}/{sequencial}/itens",
            "endpointResultados": "/v1/orgaos/{cnpj}/compras/{ano}/{sequencial}/itens/{numeroItem}/resultados",
            "contratacoesSelecionadas": len(amostra),
            "contratacoesComAtaMultipla": sum(1 for c in amostra if len(c["atas"]) > 1),
            "limiteItensPorContratacao": args.itens_por_compra,
            "quantidadeLinhasCSV": len(linhas_csv),
            "quantidadeErros": len(erros),
        },
        "contratacoes": contratacoes,
        "linhasResultados": linhas_csv,
        "erros": erros,
    }

    SAIDA_JSON.write_text(
        json.dumps(documento, ensure_ascii=False, indent=2, default=str) + "\n",
        encoding="utf-8",
    )
    if linhas_csv:
        with SAIDA_CSV.open("w", newline="", encoding="utf-8-sig") as arquivo:
            escritor = csv.DictWriter(arquivo, fieldnames=list(linhas_csv[0].keys()), delimiter=";")
            escritor.writeheader()
            escritor.writerows(linhas_csv)
    else:
        with SAIDA_CSV.open("w", newline="", encoding="utf-8-sig") as arquivo:
            escritor = csv.writer(arquivo, delimiter=";")
            escritor.writerow(["resultado"])
            escritor.writerow(["Nenhum resultado retornado na amostra"])

    print("\nDIAGNÓSTICO CONCLUÍDO")
    print(f"JSON: {SAIDA_JSON}")
    print(f"CSV:  {SAIDA_CSV}")
    print(f"Erros: {len(erros)}")
    print("A base original, o painel e o pipeline principal permaneceram intocados.")
    return 0 if contratacoes else 1


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, json.JSONDecodeError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
