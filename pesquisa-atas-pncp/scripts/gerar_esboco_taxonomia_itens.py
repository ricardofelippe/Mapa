"""Gera um primeiro esboço da taxonomia a partir das sugestões locais de itens.

Não cria categorias, não valida sugestões e não altera atas ou itens.
Entradas locais: dados/sugestoes_itens_classificacao.json e configuracao/taxonomia.json
Saídas locais: dados/esboco_taxonomia_itens.json e dados/esboco_taxonomia_itens.md
"""
from __future__ import annotations

import argparse
import json
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
ARQUIVO_SUGESTOES = ROOT / "dados" / "sugestoes_itens_classificacao.json"
ARQUIVO_TAXONOMIA = ROOT / "configuracao" / "taxonomia.json"
SAIDA_JSON = ROOT / "dados" / "esboco_taxonomia_itens.json"
SAIDA_MD = ROOT / "dados" / "esboco_taxonomia_itens.md"


def ler_json(caminho: Path) -> dict[str, Any]:
    if not caminho.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")
    dados = json.loads(caminho.read_text(encoding="utf-8"))
    if not isinstance(dados, dict):
        raise ValueError(f"Formato inválido em {caminho.name}: esperado objeto JSON.")
    return dados


def texto(valor: Any) -> str:
    return " ".join(str(valor or "").split())


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Produz um esboço analítico da taxonomia dos itens, sem aplicar classificações."
    )
    parser.add_argument("--top", type=int, default=15, help="Descrições mais recorrentes por grupo (padrão: 15).")
    args = parser.parse_args()
    if args.top < 1:
        parser.error("--top deve ser maior que zero.")

    dados = ler_json(ARQUIVO_SUGESTOES)
    tax = ler_json(ARQUIVO_TAXONOMIA)
    sugestoes = dados.get("sugestoes", [])
    pendencias = dados.get("pendencias", [])
    if not isinstance(sugestoes, list) or not isinstance(pendencias, list):
        raise ValueError("O relatório de sugestões deve conter listas 'sugestoes' e 'pendencias'.")

    familias = {f.get("id"): f for f in tax.get("familias", []) if isinstance(f, dict)}
    classificacoes = {c.get("id"): c for c in tax.get("classificacoes", []) if isinstance(c, dict)}

    grupos: dict[str, dict[str, Any]] = {}
    for cid, c in classificacoes.items():
        fid = c.get("familiaId")
        grupos[cid] = {
            "classificacaoId": cid,
            "classificacaoNome": c.get("nome", cid),
            "familiaId": fid,
            "familiaNome": familias.get(fid, {}).get("nome", "Família não identificada"),
            "statusTaxonomia": c.get("status", "não informado"),
            "quantidadeItensSugeridos": 0,
            "quantidadeDescricoesDistintas": 0,
            "quantidadeAtasRelacionadas": 0,
            "descricoesMaisFrequentes": [],
            "_descricoes": Counter(),
            "_atas": set(),
        }

    pendentes_por_descricao: Counter[str] = Counter()
    motivos = Counter()
    sugestoes_sem_taxonomia = Counter()
    for s in sugestoes:
        if not isinstance(s, dict):
            continue
        cid = s.get("classificacaoId", "SEM_ID")
        desc = texto(s.get("descricaoOriginal")) or "[sem descrição]"
        if cid not in grupos:
            sugestoes_sem_taxonomia[cid] += 1
            continue
        g = grupos[cid]
        g["quantidadeItensSugeridos"] += 1
        g["_descricoes"][desc] += 1
        atas = s.get("numerosControlePNCPAta") or []
        if isinstance(atas, list):
            g["_atas"].update(str(a) for a in atas if a)
        elif atas:
            g["_atas"].add(str(atas))

    for p in pendencias:
        if not isinstance(p, dict):
            continue
        desc = texto(p.get("descricaoOriginal")) or "[sem descrição]"
        pendentes_por_descricao[desc] += 1
        motivos[p.get("motivo", "não informado")] += 1

    saida_grupos = []
    for g in grupos.values():
        g["quantidadeDescricoesDistintas"] = len(g["_descricoes"])
        g["quantidadeAtasRelacionadas"] = len(g["_atas"])
        g["descricoesMaisFrequentes"] = [
            {"descricao": d, "quantidadeItens": q}
            for d, q in g["_descricoes"].most_common(args.top)
        ]
        for chave in ("_descricoes", "_atas"):
            del g[chave]
        if g["quantidadeItensSugeridos"] or g["statusTaxonomia"] != "inativa":
            saida_grupos.append(g)
    saida_grupos.sort(key=lambda x: (-x["quantidadeItensSugeridos"], x["classificacaoId"]))

    total = len(sugestoes) + len(pendencias)
    metadados_origem = dados.get("metadados", {})
    resultado = {
        "metadados": {
            "geradoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "tipo": "esboco_analitico_nao_validado",
            "fonteSugestoes": metadados_origem.get("fonte", "não informada"),
            "itensAnalisados": total,
            "itensComSugestao": len(sugestoes),
            "itensPendentes": len(pendencias),
            "classificacoesNaTaxonomia": len(classificacoes),
            "familiasNaTaxonomia": len(familias),
            "nenhumaClassificacaoAplicada": True,
        },
        "resumo": {
            "percentualComSugestao": round((len(sugestoes) / total) * 100, 2) if total else 0,
            "percentualPendente": round((len(pendencias) / total) * 100, 2) if total else 0,
            "descricoesPendentesDistintas": len(pendentes_por_descricao),
            "pendenciasPorMotivo": dict(motivos.most_common()),
            "sugestoesComIdForaTaxonomia": dict(sugestoes_sem_taxonomia),
        },
        "porClassificacao": saida_grupos,
        "pendenciasMaisFrequentes": [
            {"descricao": d, "quantidadeItens": q}
            for d, q in pendentes_por_descricao.most_common(args.top * 5)
        ],
        "ressalvas": [
            "Este arquivo é um esboço para orientar a evolução da taxonomia, não uma classificação validada.",
            "As sugestões automáticas ainda dependem de revisão humana.",
            "Descrições pendentes não foram convertidas automaticamente em novas categorias.",
            "Nenhuma ata, contratação ou item da base original foi alterado.",
        ],
    }

    SAIDA_JSON.parent.mkdir(parents=True, exist_ok=True)
    SAIDA_JSON.write_text(json.dumps(resultado, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    linhas = [
        "# Esboço da taxonomia dos itens — PNCP",
        "",
        f"Gerado em: {resultado['metadados']['geradoEm']}",
        "",
        "> Documento analítico preliminar. Sugestões não validadas; nenhuma classificação foi aplicada.",
        "",
        "## Panorama",
        "",
        f"- Itens analisados: **{total:,}**".replace(",", "."),
        f"- Itens com sugestão: **{len(sugestoes):,}** ({resultado['resumo']['percentualComSugestao']}%)".replace(",", "."),
        f"- Itens pendentes: **{len(pendencias):,}** ({resultado['resumo']['percentualPendente']}%)".replace(",", "."),
        f"- Descrições pendentes distintas: **{len(pendentes_por_descricao):,}**".replace(",", "."),
        f"- Estrutura atual: **{len(familias)} famílias** e **{len(classificacoes)} classificações específicas**",
        "",
        "## Sugestões agrupadas por classificação",
        "",
    ]
    for g in saida_grupos:
        if not g["quantidadeItensSugeridos"]:
            continue
        linhas.extend([
            f"### {g['classificacaoId']} — {g['classificacaoNome']}",
            "",
            f"Família: {g['familiaId']} — {g['familiaNome']} | Itens sugeridos: {g['quantidadeItensSugeridos']:,} | Descrições distintas: {g['quantidadeDescricoesDistintas']:,}".replace(",", "."),
        ])
        for d in g["descricoesMaisFrequentes"][:args.top]:
            linhas.append(f"- {d['descricao']} — {d['quantidadeItens']:,} itens".replace(",", "."))
        linhas.append("")
    linhas.extend(["## Pendências mais recorrentes", ""])
    for i, d in enumerate(resultado["pendenciasMaisFrequentes"], 1):
        linhas.append(f"{i}. {d['descricao']} — {d['quantidadeItens']:,} itens".replace(",", "."))
    linhas.extend(["", "## Pendências por motivo", ""])
    for motivo, qtd in motivos.most_common():
        linhas.append(f"- {motivo}: {qtd:,}".replace(",", "."))
    linhas.extend(["", "## Ressalvas", ""] + [f"- {r}" for r in resultado["ressalvas"]])
    SAIDA_MD.write_text("\n".join(linhas) + "\n", encoding="utf-8")

    print("ESBOÇO DA TAXONOMIA GERADO")
    print(f"Itens analisados: {total}")
    print(f"Com sugestão: {len(sugestoes)} ({resultado['resumo']['percentualComSugestao']}%)")
    print(f"Pendentes: {len(pendencias)} ({resultado['resumo']['percentualPendente']}%)")
    print(f"Descrições pendentes distintas: {len(pendentes_por_descricao)}")
    print(f"Classificações com sugestões: {sum(bool(g['quantidadeItensSugeridos']) for g in saida_grupos)}")
    print(f"Saídas: {SAIDA_JSON} e {SAIDA_MD}")
    print("Nenhuma classificação foi aplicada.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, KeyError, TypeError, json.JSONDecodeError) as exc:
        raise SystemExit(f"ERRO: {type(exc).__name__}: {exc}")
