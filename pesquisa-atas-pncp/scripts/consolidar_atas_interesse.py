"""Consolida atas de interesse por contratação e grupo.

Entrada local: dados/atas_interesse.json
Saídas locais:
  dados/contratacoes_interesse.json
  dados/contratacoes_interesse.csv

Não consulta o PNCP e não altera os arquivos de origem.
"""
from __future__ import annotations

import csv
import json
import sys
from collections import defaultdict
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
ENTRADA = ROOT / "dados" / "atas_interesse.json"
SAIDA_JSON = ROOT / "dados" / "contratacoes_interesse.json"
SAIDA_CSV = ROOT / "dados" / "contratacoes_interesse.csv"


def carregar() -> dict[str, Any]:
    if not ENTRADA.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {ENTRADA}")
    dados = json.loads(ENTRADA.read_text(encoding="utf-8"))
    if not isinstance(dados, dict) or not isinstance(dados.get("resultados"), list):
        raise ValueError("Estrutura inválida: esperado JSON com lista 'resultados'.")
    return dados


def executar() -> int:
    dados = carregar()
    grupos: dict[tuple[str, str], dict[str, Any]] = {}

    for resultado in dados["resultados"]:
        if not isinstance(resultado, dict):
            continue
        original = resultado.get("registroOriginal") or {}
        compra = original.get("numeroControlePNCPCompra")
        ata = original.get("numeroControlePNCPAta") or resultado.get("numeroControlePNCPAta")
        if not compra:
            # Sem chave de contratação não se inventa agrupamento.
            compra = f"SEM_COMPRA:{ata or len(grupos) + 1}"
        for grupo in resultado.get("gruposIdentificados") or []:
            gid = grupo.get("id")
            nome = grupo.get("nome")
            if not gid or not nome:
                continue
            chave = (str(compra), str(gid))
            if chave not in grupos:
                grupos[chave] = {
                    "numeroControlePNCPCompra": str(compra),
                    "grupoId": str(gid),
                    "grupo": str(nome),
                    "numeroControlePNCPAtas": [],
                    "objetos": [],
                    "evidencias": set(),
                    "orgaos": set(),
                    "possibilidadeAdesao": set(),
                }
            item = grupos[chave]
            if ata and ata not in item["numeroControlePNCPAtas"]:
                item["numeroControlePNCPAtas"].append(ata)
            objeto = resultado.get("objetoContratacao") or original.get("objetoContratacao")
            if objeto and objeto not in item["objetos"]:
                item["objetos"].append(objeto)
            item["evidencias"].update(grupo.get("evidencias") or [])
            orgao = original.get("nomeOrgao")
            if orgao:
                item["orgaos"].add(orgao)
            adesao = original.get("possibilidadeAdesao")
            if adesao is not None:
                item["possibilidadeAdesao"].add(adesao)

    registros = []
    for item in grupos.values():
        registros.append({
            "numeroControlePNCPCompra": item["numeroControlePNCPCompra"],
            "grupoId": item["grupoId"],
            "grupo": item["grupo"],
            "quantidadeAtas": len(item["numeroControlePNCPAtas"]),
            "numeroControlePNCPAtas": sorted(item["numeroControlePNCPAtas"]),
            "orgaos": sorted(item["orgaos"]),
            "possibilidadeAdesaoValores": sorted(item["possibilidadeAdesao"], key=str),
            "evidencias": sorted(item["evidencias"]),
            "objetos": item["objetos"],
        })

    registros.sort(key=lambda x: (x["grupo"], x["numeroControlePNCPCompra"]))
    resumo: dict[str, int] = defaultdict(int)
    for item in registros:
        resumo[item["grupo"]] += 1

    saida = {
        "metadados": {
            "fonte": ENTRADA.name,
            "contratacoesPorGrupo": len(registros),
            "criterioAgrupamento": "numeroControlePNCPCompra + grupoId",
            "naoConsultaApi": True,
            "naoAlteraDadosOriginais": True,
            "nota": "Uma contratação pode aparecer em mais de um grupo. Atas sem identificador de compra recebem chave técnica isolada e não são fundidas.",
        },
        "resumoPorGrupo": [
            {"grupo": grupo, "quantidadeContratacoes": quantidade}
            for grupo, quantidade in sorted(resumo.items())
        ],
        "contratacoes": registros,
    }

    SAIDA_JSON.parent.mkdir(parents=True, exist_ok=True)
    temporario = SAIDA_JSON.with_suffix(".tmp")
    temporario.write_text(json.dumps(saida, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    temporario.replace(SAIDA_JSON)

    with SAIDA_CSV.open("w", encoding="utf-8-sig", newline="") as arquivo:
        campos = [
            "grupo", "numeroControlePNCPCompra", "quantidadeAtas",
            "numeroControlePNCPAtas", "orgaos", "possibilidadeAdesaoValores",
            "evidencias", "objetos",
        ]
        escritor = csv.DictWriter(arquivo, fieldnames=campos, delimiter=";")
        escritor.writeheader()
        for item in registros:
            escritor.writerow({
                "grupo": item["grupo"],
                "numeroControlePNCPCompra": item["numeroControlePNCPCompra"],
                "quantidadeAtas": item["quantidadeAtas"],
                "numeroControlePNCPAtas": " | ".join(item["numeroControlePNCPAtas"]),
                "orgaos": " | ".join(item["orgaos"]),
                "possibilidadeAdesaoValores": " | ".join(map(str, item["possibilidadeAdesaoValores"])),
                "evidencias": " | ".join(item["evidencias"]),
                "objetos": " || ".join(item["objetos"]),
            })

    print("CONSOLIDAÇÃO POR CONTRATAÇÃO CONCLUÍDA")
    print(f"Atas de origem: {len(dados['resultados']):,}")
    print(f"Contratações por grupo: {len(registros):,}")
    print("Resultados por grupo:")
    for item in saida["resumoPorGrupo"]:
        print(f"  {item['grupo']}: {item['quantidadeContratacoes']:,}")
    print(f"JSON: {SAIDA_JSON}")
    print(f"CSV:  {SAIDA_CSV}")
    print("Nenhuma consulta ao PNCP ou alteração da base original foi realizada.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(executar())
    except (OSError, ValueError, TypeError, json.JSONDecodeError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
