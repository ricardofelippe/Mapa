"""Sugere a natureza da contratação para cada item PNCP, sem alterar dados originais.

A classificação é conservadora: somente expressões explícitas e inequívocas geram
sugestão. Descrições genéricas, mistas ou ambíguas permanecem pendentes.

Entrada: dados/itens_contratacoes_completo.json
Saída: dados/sugestoes_natureza_itens.json
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
ITENS = ROOT / "dados" / "itens_contratacoes_completo.json"
TAXONOMIA = ROOT / "configuracao" / "taxonomia.json"
SAIDA = ROOT / "dados" / "sugestoes_natureza_itens.json"

CAMPOS_DESCRICAO = (
    "descricao", "descricaoItem", "descricaoDetalhada", "descricaoResumida",
    "objeto", "nome", "especificacao", "especificacaoTecnica",
)

# Expressões fortes: não classificar apenas porque o item é um bem ou contém
# palavras contextuais como "manutenção", "engenharia" ou "instalação".
REGRAS: dict[str, list[str]] = {
    "N001": [
        r"\baquisicao de\b", r"\bcompra de\b", r"\bfornecimento de\b",
        r"\bfornecimento continuo de\b", r"\bfornecimento parcelado de\b",
    ],
    "N002": [
        r"\bservicos? de\b", r"\bprestacao de servicos?\b",
        r"\bcontratacao de servicos?\b", r"\bexecucao de servicos?\b",
        r"\bmanutencao (?:preventiva|corretiva|predial|de equipamentos?|de sistemas?|de maquinas?|de veiculos?)\b",
        r"\binstalacao e manutencao\b", r"\blimpeza tecnica\b",
        r"\bconservacao de\b", r"\bagenciamento de\b",
        r"\bapoio tecnico\b", r"\bapoio administrativo\b",
        r"\bconsultoria\b", r"\b assessoria\b", r"\btreinamento\b",
        r"\bservico continuado\b", r"\bservicos continuados\b",
    ],
    "N003": [
        r"\bexecucao de obras?\b", r"\bobra de engenharia\b",
        r"\bconstrucao de\b", r"\bampliacao de edificio\b",
        r"\breforma de edificio\b", r"\bempreitada (?:global|por preco unitario)\b",
    ],
    "N004": [
        r"\blocacao de\b", r"\baluguel de\b",
        r"\blocacao (?:de bens? moveis?|de imoveis?|de veiculos?|de equipamentos?)\b",
    ],
    "N005": [
        r"\blicenciamento de uso\b", r"\blicenca de uso\b",
        r"\bcessao de direito de uso\b", r"\bassinatura de software\b",
        r"\bsubscricao de software\b", r"\bdireito de uso de\b",
    ],
    "N006": [
        r"\bcomodato\b", r"\bcessao gratuita de uso\b",
        r"\bcessao nao onerosa de uso\b",
    ],
}

NOMES = {
    "N001": "Aquisição/fornecimento",
    "N002": "Serviço",
    "N003": "Obra",
    "N004": "Locação",
    "N005": "Licenciamento/direito de uso",
    "N006": "Comodato/cessão de uso",
}


def normalizar(texto: str) -> str:
    texto = unicodedata.normalize("NFKD", texto.lower())
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", texto).strip()


def ler_json(caminho: Path) -> Any:
    if not caminho.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")
    return json.loads(caminho.read_text(encoding="utf-8"))


def descricao_item(item: dict[str, Any]) -> str:
    for campo in CAMPOS_DESCRICAO:
        valor = item.get(campo)
        if isinstance(valor, str) and valor.strip():
            return valor.strip()
    for chave, valor in item.items():
        if any(t in chave.lower() for t in ("descricao", "especificacao")):
            if isinstance(valor, str) and valor.strip():
                return valor.strip()
    return ""


def principal() -> int:
    parser = argparse.ArgumentParser(
        description="Gera sugestões conservadoras de natureza da contratação por item."
    )
    parser.add_argument("--limite", type=int, default=0,
                        help="Limita itens para teste; 0 processa todos.")
    parser.add_argument("--substituir", action="store_true",
                        help="Autoriza substituir relatório anterior deste gerador.")
    args = parser.parse_args()
    if args.limite < 0:
        raise ValueError("--limite não pode ser negativo.")
    if SAIDA.exists() and not args.substituir:
        raise FileExistsError(f"{SAIDA.name} já existe. Use --substituir para regenerar.")

    coleta = ler_json(ITENS)
    tax = ler_json(TAXONOMIA)
    if not isinstance(coleta, dict) or not isinstance(coleta.get("contratacoes"), list):
        raise ValueError("itens_contratacoes_completo.json deve conter 'contratacoes'.")
    catalogo = {n.get("id"): n for n in tax.get("naturezasContratacao", [])
                if isinstance(n, dict)}
    faltantes = set(REGRAS) - set(catalogo)
    if faltantes:
        raise ValueError("Naturezas ausentes na taxonomia.json: " + ", ".join(sorted(faltantes)))

    padroes = {nid: [re.compile(p) for p in pats] for nid, pats in REGRAS.items()}
    sugestoes: list[dict[str, Any]] = []
    pendencias: list[dict[str, Any]] = []
    por_natureza: Counter[str] = Counter()
    total = 0

    for contrato in coleta["contratacoes"]:
        if not isinstance(contrato, dict):
            continue
        compra_id = contrato.get("numeroControlePNCPCompra", "")
        itens = contrato.get("itens", [])
        if not isinstance(itens, list):
            continue
        for item in itens:
            if not isinstance(item, dict):
                continue
            if args.limite and total >= args.limite:
                break
            total += 1
            desc = descricao_item(item)
            texto = normalizar(desc)
            numero = item.get("numeroItem", item.get("numero", item.get("id")))
            chave = f"{compra_id}#{numero if numero is not None else total}"
            base = {
                "chaveItem": chave,
                "numeroControlePNCPCompra": compra_id,
                "numeroItem": numero,
                "descricaoOriginal": desc,
            }
            encontradas = [
                nid for nid, lista in padroes.items()
                if texto and any(p.search(texto) for p in lista)
            ]

            if len(encontradas) == 1:
                nid = encontradas[0]
                sugestoes.append({
                    **base,
                    "naturezaId": nid,
                    "naturezaNome": NOMES[nid],
                    "origem": "regra_lexical_conservadora",
                    "confianca": "media",
                    "status": "sugerido",
                    "justificativa": "Expressão explícita identificada na descrição; requer validação humana.",
                })
                por_natureza[nid] += 1
            else:
                motivo = (
                    "descricao_ausente" if not desc else
                    "sem_evidencia_explicita" if not encontradas else
                    "naturezas_conflitantes_ou_contratacao_mista"
                )
                pendencias.append({
                    **base,
                    "motivo": motivo,
                    "naturezasCandidatas": encontradas,
                    "status": "aberta",
                })
        if args.limite and total >= args.limite:
            break

    resultado = {
        "metadados": {
            "versao": 1,
            "geradoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "fonte": "itens_contratacoes_completo.json",
            "criterio": "Somente expressões explícitas; natureza não é inferida apenas pelo nome do bem.",
            "itensAnalisados": total,
            "limiteAplicado": args.limite or None,
            "naoAplicadoAsAtas": True,
            "naoAlteraDadosOriginais": True,
            "nota": "Sugestões pendentes de validação humana. Ausência de sugestão não significa ausência de natureza.",
        },
        "resumo": {
            "itensComSugestao": len(sugestoes),
            "itensPendentes": len(pendencias),
            "percentualComSugestao": round(len(sugestoes) * 100 / total, 2) if total else 0,
            "sugestoesPorNatureza": [
                {"naturezaId": nid, "nome": NOMES[nid], "quantidadeItens": qtd}
                for nid, qtd in por_natureza.most_common()
            ],
            "pendenciasPorMotivo": [
                {"motivo": motivo, "quantidadeItens": qtd}
                for motivo, qtd in Counter(p["motivo"] for p in pendencias).most_common()
            ],
        },
        "sugestoes": sugestoes,
        "pendencias": pendencias,
    }

    SAIDA.parent.mkdir(parents=True, exist_ok=True)
    temporario = SAIDA.with_suffix(".tmp")
    temporario.write_text(json.dumps(resultado, ensure_ascii=False, indent=2) + "\n",
                          encoding="utf-8")
    temporario.replace(SAIDA)

    print("SUGESTÕES DE NATUREZA CONCLUÍDAS")
    print(f"Itens analisados: {total}")
    print(f"Com sugestão: {len(sugestoes)}")
    print(f"Pendentes: {len(pendencias)}")
    print(f"Saída: {SAIDA}")
    print("Nenhuma classificação ou natureza foi aplicada às atas.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(principal())
    except (OSError, ValueError, KeyError, TypeError, json.JSONDecodeError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
