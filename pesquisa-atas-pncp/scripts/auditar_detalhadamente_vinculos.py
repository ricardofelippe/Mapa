"""Auditoria detalhada e local dos vínculos entre compras, atas e itens PNCP.

Gera um relatório PRIVADO em dados/ para explicar divergências entre quantidade
de registros e quantidade de atas distintas por compra, além de validar as
chaves dos itens nas compras com uma única ata.

Não exporta descrições nem valores dos itens. Não altera as bases de origem.
Não publicar o relatório gerado: ele contém identificadores operacionais.
"""
from __future__ import annotations

import argparse
import json
import sys
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any, Iterator

ROOT = Path(__file__).resolve().parents[1]
ATAS_PADRAO = ROOT / "dados" / "atas_classificacao.json"
ITENS_PADRAO = ROOT / "dados" / "itens_contratacoes_completo.json"
SAIDA_PADRAO = ROOT / "dados" / "auditoria_detalhada_vinculos.json"


def normalizar_chave(valor: Any) -> str:
    """Normaliza apenas espaços externos; não altera zeros ou pontuação."""
    if isinstance(valor, str):
        return valor.strip()
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        return str(valor)
    return ""


def iterar_contratacoes(caminho: Path) -> Iterator[dict[str, Any]]:
    try:
        import ijson
    except ImportError as exc:
        raise RuntimeError(
            "Dependência ijson ausente. Execute: python -m pip install -r requirements.txt"
        ) from exc
    if not caminho.is_file():
        raise FileNotFoundError(f"Base de itens não encontrada: {caminho}")
    with caminho.open("rb") as arquivo:
        for contrato in ijson.items(arquivo, "contratacoes.item"):
            if isinstance(contrato, dict):
                yield contrato


def carregar_vinculos(caminho: Path) -> tuple[dict[str, list[dict[str, Any]]], dict[str, Any]]:
    if not caminho.is_file():
        raise FileNotFoundError(f"Cadastro de atas não encontrado: {caminho}")
    documento = json.loads(caminho.read_text(encoding="utf-8"))
    registros = documento.get("registros") if isinstance(documento, dict) else None
    if not isinstance(registros, list):
        raise ValueError("Cadastro de atas deve conter a lista 'registros'.")

    por_compra: dict[str, list[dict[str, Any]]] = defaultdict(list)
    registros_sem_compra = []
    registros_sem_ata = []
    variantes_compra: dict[str, set[str]] = defaultdict(set)
    variantes_ata: dict[str, set[str]] = defaultdict(set)

    for indice, registro in enumerate(registros):
        if not isinstance(registro, dict):
            continue
        compra_original = registro.get("numeroControlePNCPCompra")
        ata_original = registro.get("numeroControlePNCPAta")
        compra = normalizar_chave(compra_original)
        ata = normalizar_chave(ata_original)
        if not compra:
            registros_sem_compra.append(indice)
        if not ata:
            registros_sem_ata.append(indice)
        if compra:
            variantes_compra[compra].add(compra_original if isinstance(compra_original, str) else "")
            por_compra[compra].append({
                "indiceRegistroCadastro": indice,
                "numeroControlePNCPAta": ata,
                "valorAtaOriginal": ata_original,
            })
        if ata:
            variantes_ata[ata].add(ata_original if isinstance(ata_original, str) else "")

    resumo = {
        "registrosValidos": sum(1 for x in registros if isinstance(x, dict)),
        "registrosSemCompra": registros_sem_compra,
        "registrosSemAta": registros_sem_ata,
        "comprasComMaisDeUmRegistro": sum(len(v) > 1 for v in por_compra.values()),
        "comprasComMaisDeUmaAtaDistinta": sum(
            len({x["numeroControlePNCPAta"] for x in v if x["numeroControlePNCPAta"]}) > 1
            for v in por_compra.values()
        ),
        "comprasComRegistroRepetidoDaMesmaAta": sum(
            len([x["numeroControlePNCPAta"] for x in v if x["numeroControlePNCPAta"]])
            > len({x["numeroControlePNCPAta"] for x in v if x["numeroControlePNCPAta"]})
            for v in por_compra.values()
        ),
        "identificadoresAtaRepetidosGlobalmente": sum(
            1 for _, count in Counter(
                x["numeroControlePNCPAta"]
                for valores in por_compra.values()
                for x in valores if x["numeroControlePNCPAta"]
            ).items() if count > 1
        ),
        "comprasComVariacaoDeEspacosNaChave": sum(len(v) > 1 for v in variantes_compra.values()),
        "atasComVariacaoDeEspacosNaChave": sum(len(v) > 1 for v in variantes_ata.values()),
    }
    return dict(por_compra), resumo


def auditar(arquivo_atas: Path, arquivo_itens: Path) -> dict[str, Any]:
    por_compra, resumo_atas = carregar_vinculos(arquivo_atas)
    contratos_vistos: Counter[str] = Counter()
    compras_com_ata_unica: dict[str, dict[str, Any]] = {}
    compras_com_mais_de_uma_ata: set[str] = set()
    compras_sem_ata: set[str] = set()
    compras_sem_chave = 0
    itens_total = 0
    itens_sem_numero_item = 0
    itens_com_numero_item = 0
    itens_com_numero_duplicado_na_compra = 0
    itens_sem_lista = 0
    compras_duplicadas_na_base_itens: list[str] = []
    detalhes_anomalias: list[dict[str, Any]] = []

    for contrato in iterar_contratacoes(arquivo_itens):
        compra_original = contrato.get("numeroControlePNCPCompra")
        compra = normalizar_chave(compra_original)
        if not compra:
            compras_sem_chave += 1
            continue
        contratos_vistos[compra] += 1
        vinculacoes = por_compra.get(compra, [])
        atas_distintas = sorted({
            x["numeroControlePNCPAta"] for x in vinculacoes
            if x["numeroControlePNCPAta"]
        })
        itens = contrato.get("itens")
        if not isinstance(itens, list):
            itens = []
            itens_sem_lista += 1

        chaves_itens: list[str] = []
        itens_sem_numero_contrato = 0
        for item in itens:
            if not isinstance(item, dict):
                continue
            itens_total += 1
            numero_item = normalizar_chave(item.get("numeroItem"))
            if not numero_item:
                itens_sem_numero_item += 1
                itens_sem_numero_contrato += 1
            else:
                itens_com_numero_item += 1
                chaves_itens.append(numero_item)

        repetidos = sorted(k for k, n in Counter(chaves_itens).items() if n > 1)
        itens_com_numero_duplicado_na_compra += sum(Counter(chaves_itens)[k] - 1 for k in repetidos)

        if len(atas_distintas) == 1:
            entrada = compras_com_ata_unica.setdefault(compra, {
                "numeroControlePNCPCompra": compra,
                "numeroControlePNCPAta": atas_distintas[0],
                "registrosAtaNoCadastro": len(vinculacoes),
                "contratosNaBaseItens": 0,
                "itens": [],
                "itensSemNumeroItem": 0,
                "numerosItemDuplicados": [],
            })
            entrada["contratosNaBaseItens"] += 1
            entrada["itens"].extend(chaves_itens)
            entrada["itensSemNumeroItem"] += itens_sem_numero_contrato
            entrada["numerosItemDuplicados"].extend(repetidos)
        elif len(atas_distintas) > 1:
            compras_com_mais_de_uma_ata.add(compra)
        else:
            compras_sem_ata.add(compra)

        if len(vinculacoes) > 1 or len(atas_distintas) != 1 or repetidos or itens_sem_numero_contrato:
            detalhes_anomalias.append({
                "numeroControlePNCPCompra": compra,
                "quantidadeRegistrosAta": len(vinculacoes),
                "quantidadeAtasDistintas": len(atas_distintas),
                "identificadoresAtaDistintos": atas_distintas,
                "indicesRegistrosCadastro": [x["indiceRegistroCadastro"] for x in vinculacoes],
                "quantidadeItens": len(itens),
                "itensSemNumeroItem": itens_sem_numero_contrato,
                "numerosItemDuplicadosNaContratacao": repetidos,
            })

    for compra, quantidade in contratos_vistos.items():
        if quantidade > 1:
            compras_duplicadas_na_base_itens.append(compra)

    for compra, entrada in compras_com_ata_unica.items():
        contagem = Counter(entrada["itens"])
        entrada["numerosItemDuplicados"] = sorted(
            numero for numero, quantidade in contagem.items() if quantidade > 1
        )
        entrada["quantidadeItens"] = len(entrada["itens"])
        entrada["quantidadeNumerosItemDistintos"] = len(contagem)
        entrada["chaveItemValidada"] = (
            entrada["contratosNaBaseItens"] == 1
            and entrada["itensSemNumeroItem"] == 0
            and len(contagem) == len(entrada["itens"])
            and len(entrada["itens"]) > 0
        )

    quantidade_registros_multiplos = resumo_atas["comprasComMaisDeUmRegistro"]
    quantidade_atas_distintas_multiplas = resumo_atas["comprasComMaisDeUmaAtaDistinta"]
    return {
        "metadados": {
            "versao": 1,
            "geradoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "arquivoAtas": arquivo_atas.name,
            "arquivoItens": arquivo_itens.name,
            "baseOriginalAlterada": False,
            "classificacao": "RELATORIO LOCAL PRIVADO — contém identificadores operacionais",
            "normalizacao": "somente remoção de espaços externos das chaves; sem alterar zeros ou pontuação",
            "observacao": "Não contém descrições, quantidades físicas nem valores monetários dos itens.",
        },
        "resumo": {
            **resumo_atas,
            "diferencaRegistrosMultiplosMenosAtasDistintas": (
                quantidade_registros_multiplos - quantidade_atas_distintas_multiplas
            ),
            "contratacoesLidasComChave": len(contratos_vistos),
            "contratosSemChave": compras_sem_chave,
            "comprasComAtaUnicaNaBaseItens": len(compras_com_ata_unica),
            "comprasComMultiplasAtasNaBaseItens": len(compras_com_mais_de_uma_ata),
            "comprasSemAtaNaBaseItens": len(compras_sem_ata),
            "comprasDuplicadasNaBaseItens": [
                {"numeroControlePNCPCompra": k, "ocorrencias": v}
                for k, v in sorted(contratos_vistos.items()) if v > 1
            ],
            "itensTotal": itens_total,
            "itensComNumeroItem": itens_com_numero_item,
            "itensSemNumeroItem": itens_sem_numero_item,
            "itensComNumeroItemDuplicadoNaContratacao": itens_com_numero_duplicado_na_compra,
            "contratosSemListaDeItens": itens_sem_lista,
        },
        "anomaliasCadastro": detalhes_anomalias,
        "candidatasAtaUnica": list(compras_com_ata_unica.values()),
    }


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Audita em detalhe os vínculos compra–ata e a chave numeroItem."
    )
    parser.add_argument("--atas", type=Path, default=ATAS_PADRAO)
    parser.add_argument("--itens", type=Path, default=ITENS_PADRAO)
    parser.add_argument("--saida", type=Path, default=SAIDA_PADRAO)
    args = parser.parse_args()

    relatorio = auditar(args.atas, args.itens)
    args.saida.parent.mkdir(parents=True, exist_ok=True)
    temporario = args.saida.with_suffix(args.saida.suffix + ".tmp")
    temporario.write_text(
        json.dumps(relatorio, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    temporario.replace(args.saida)

    print("AUDITORIA DETALHADA CONCLUÍDA")
    print(json.dumps(relatorio["resumo"], ensure_ascii=False, indent=2))
    print(f"Relatório privado salvo em: {args.saida}")
    print("Não publicar este relatório: contém identificadores operacionais.")
    print("As bases originais não foram alteradas.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, RuntimeError, json.JSONDecodeError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
